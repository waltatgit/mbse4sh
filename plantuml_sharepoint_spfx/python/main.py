"""PlantUML -> SharePoint via Microsoft Graph v1.0; offline HTML chart output.

This is a functional reference implementation with a deliberately restricted PlantUML
subset. It does not deploy SPFx or embed dashboards into modern SharePoint pages.
"""
from __future__ import annotations
import argparse
import configparser
from collections import Counter
from datetime import date, datetime
import html
import json
import os
from pathlib import Path
import re
import sys
import time
import uuid
from urllib.parse import quote, urlparse

import requests
from openpyxl import load_workbook
from hierarchy import hierarchy_specs, validate_forest

TYPES = {"String": "text", "Text": "text", "Integer": "number", "Real": "number",
         "Boolean": "boolean", "Date": "dateTime", "DateTime": "dateTime",
         "URI": "hyperlinkOrPicture", "UnlimitedNatural": "number"}
NAME = r"[A-Za-z_][A-Za-z0-9_]*"
CLASS_START = re.compile(rf"^(class|abstract class|enum)\s+({NAME})\s*\{{?\s*$")
ATTRIBUTE = re.compile(rf"^([+#~-])?\s*({NAME})\s*:\s*({NAME})(?:\s*=\s*(.*))?$")
ASSOC = re.compile(rf'^({NAME})\s+"([0-9.*]+)"\s+(<--|-->|--)\s+"([0-9.*]+)"\s+({NAME})(?:\s*:\s*.+)?$')


def parse_puml(path):
    classes, enums, associations = {}, {}, []
    active, kind = None, None
    for number, original in enumerate(Path(path).read_text(encoding="utf-8").splitlines(), 1):
        line = original.strip()
        if not line or line.startswith("'") or line in ("@startuml", "@enduml"):
            continue
        if line == "}":
            if active is None:
                raise ValueError(f"Line {number}: unexpected closing brace")
            active = kind = None
            continue
        if active is None:
            match = CLASS_START.fullmatch(line)
            if match:
                kind, active = match.groups()
                target = enums if kind == "enum" else classes
                if active in classes or active in enums:
                    raise ValueError(f"Line {number}: duplicate type {active}")
                target[active] = []
                continue
            match = ASSOC.fullmatch(line)
            if match:
                associations.append(match.groups())
                continue
            raise ValueError(f"Line {number}: unsupported PlantUML: {line}")
        if kind == "enum":
            if not re.fullmatch(NAME, line):
                raise ValueError(f"Line {number}: invalid enum literal")
            enums[active].append(line)
        else:
            match = ATTRIBUTE.fullmatch(line)
            if not match:
                raise ValueError(f"Line {number}: unsupported attribute: {line}")
            _, name, typ, default = match.groups()
            if any(a["name"] == name for a in classes[active]):
                raise ValueError(f"Line {number}: duplicate attribute {name}")
            classes[active].append({"name": name, "type": typ, "default": default})
    if active is not None:
        raise ValueError("Unclosed class or enum")
    for cls, attrs in classes.items():
        for a in attrs:
            if a["type"] not in TYPES and a["type"] not in enums and a["type"] not in classes:
                raise ValueError(f"Unknown type {cls}.{a['name']}: {a['type']}")
    for left, _, _, _, right in associations:
        if left not in classes or right not in classes:
            raise ValueError(f"Association references undefined class: {left}, {right}")
    return {"classes": classes, "enums": enums, "associations": associations}


def read_config(path):
    p = Path(path)
    raw = p.read_text(encoding="utf-8")
    # Legacy dotted entries become class sections, except dashboard directives.
    if not re.search(r"^\s*\[", raw, re.M):
        sections = {}
        for line in raw.splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            left, sep, value = line.partition("=")
            if not sep or "." not in left:
                raise ValueError(f"Invalid configuration line: {line}")
            cls, key = left.strip().split(".", 1)
            if value.strip().lower() in ("pie", "time", "bar", "column", "kpi", "table", "hierarchy"):
                sections.setdefault(f"Dashboard.{cls}.{key}", {})["type"] = value.strip()
                sections[f"Dashboard.{cls}.{key}"]["parent_field" if value.strip().lower() == "hierarchy" else "field"] = key
            else:
                sections.setdefault(cls, {})[key] = value.strip()
        cp = configparser.ConfigParser(interpolation=None)
        cp.read_dict(sections)
    else:
        cp = configparser.ConfigParser(interpolation=None)
        cp.read_string(raw)
    return cp, p.parent


def resolve_file(base, name):
    p = Path(os.path.expanduser(name))
    return p if p.is_absolute() else base / p


def read_rows(file):
    wb = load_workbook(file, read_only=True, data_only=True)
    try:
        rows = wb.active.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers:
            return []
        if any(not isinstance(h, str) or not h.strip() for h in headers) or len(set(headers)) != len(headers):
            raise ValueError(f"Invalid or duplicate Excel headers: {file}")
        return [dict(zip(headers, row)) for row in rows if any(v is not None for v in row)]
    finally:
        wb.close()


def id_field(cls, config):
    return cls + config.get("Defaults", "id_suffix", fallback="_ID")


def validate_rows(model, cls, rows, config):
    allowed = {a["name"] for a in model["classes"][cls]} | {id_field(cls, config)}
    if rows:
        extra = set(rows[0]) - allowed - {"document_filename"}
        if extra:
            raise ValueError(f"Unexpected Excel columns for {cls}: {sorted(extra)}")
    seen = set()
    for row in rows:
        key = row.get(id_field(cls, config))
        if key is not None:
            if str(key) in seen:
                raise ValueError(f"Duplicate {cls} key: {key}")
            seen.add(str(key))
        for a in model["classes"][cls]:
            value = row.get(a["name"])
            if value is None or value == "":
                continue
            if a["type"] in model["enums"] and str(value) not in model["enums"][a["type"]]:
                raise ValueError(f"Invalid enum {cls}.{a['name']}: {value}")
            if a["type"] in ("Date", "DateTime") and not isinstance(value, (date, datetime)):
                try:
                    datetime.fromisoformat(str(value))
                except ValueError as exc:
                    raise ValueError(f"Invalid date {cls}.{a['name']}: {value}") from exc


def column_spec(attr, model, list_ids=None, id_suffix="_ID"):
    typ = attr["type"]
    spec = {"name": attr["name"], "displayName": attr["name"]}
    if typ in model["classes"]:
        if list_ids is None:
            return {**spec, "lookup": {"target": typ}}
        return {**spec, "lookup": {"listId": list_ids[typ], "columnName": typ + id_suffix}}
    if typ in model["enums"]:
        spec["choice"] = {"choices": model["enums"][typ], "displayAs": "dropDownMenu"}
    elif typ == "Text":
        spec["text"] = {"allowMultipleLines": True}
    elif typ == "Date":
        spec["dateTime"] = {"format": "dateOnly"}
    else:
        spec[TYPES[typ]] = {}
    return spec


def plan(model, config):
    return {"lists": [{"name": cls, "key": id_field(cls, config),
                       "columns": [column_spec(a, model) for a in attrs]}
                      for cls, attrs in model["classes"].items()],
            "dashboards": [s for s in config.sections() if s.startswith("Dashboard.")]}


class Graph:
    # Authentication dependency is loaded only for live SharePoint operations.
    def __init__(self, site_url):
        import msal
        tenant = os.environ["SHAREPOINT_TENANT_ID"]
        client = os.environ["SHAREPOINT_CLIENT_ID"]
        secret = os.environ.get("SHAREPOINT_CLIENT_SECRET")
        cert_path = os.environ.get("SHAREPOINT_CERTIFICATE_PATH")
        credential = {"client_credential": secret} if secret else {}
        if cert_path:
            credential = {"client_credential": {"private_key": Path(cert_path).read_text(),
                          "thumbprint": os.environ["SHAREPOINT_CERTIFICATE_THUMBPRINT"]}}
        if not credential:
            raise ValueError("Set SHAREPOINT_CLIENT_SECRET or certificate credentials")
        app = msal.ConfidentialClientApplication(client,
              authority=f"https://login.microsoftonline.com/{tenant}", **credential)
        token = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
        if "access_token" not in token:
            raise RuntimeError(f"Authentication failed: {token.get('error_description', token)}")
        self.session = requests.Session()
        self.session.headers.update({"Authorization": "Bearer " + token["access_token"]})
        parsed = urlparse(site_url)
        if parsed.scheme != "https" or not parsed.hostname:
            raise ValueError("site_url must be HTTPS")
        site_path = parsed.path.rstrip("/")
        self.site = self.request("GET", f"/sites/{parsed.hostname}:{site_path}")["id"]

    def request(self, method, path, **kwargs):
        url = path if path.startswith("https://graph.microsoft.com/") else "https://graph.microsoft.com/v1.0" + path
        for attempt in range(6):
            r = self.session.request(method, url, timeout=90, **kwargs)
            if r.status_code in (429, 500, 502, 503, 504):
                if attempt == 5:
                    r.raise_for_status()
                time.sleep(min(int(r.headers.get("Retry-After", 2 ** attempt)), 30))
                continue
            if not r.ok:
                raise RuntimeError(f"Graph {method} {url}: {r.status_code} {r.text[:800]}")
            return r.json() if r.content else {}
        raise RuntimeError("Retries exhausted")

    def all(self, path):
        values = []
        while path:
            result = self.request("GET", path)
            values.extend(result.get("value", []))
            path = result.get("@odata.nextLink")
        return values

    def lists(self):
        return {x["displayName"]: x for x in self.all(f"/sites/{self.site}/lists")}

    def ensure_list(self, name, library=False):
        existing = self.lists()
        if name in existing:
            return existing[name]["id"]
        template = "documentLibrary" if library else "genericList"
        return self.request("POST", f"/sites/{self.site}/lists", json={
            "displayName": name, "list": {"template": template}})["id"]

    def ensure_column(self, list_id, spec):
        path = f"/sites/{self.site}/lists/{list_id}/columns"
        existing = {c["name"]: c for c in self.all(path)}
        if spec["name"] in existing:
            return existing[spec["name"]]
        return self.request("POST", path, json=spec)

    def items(self, list_id):
        return self.all(f"/sites/{self.site}/lists/{list_id}/items?$expand=fields&$top=200")

    def upsert(self, list_id, fields, key, existing):
        val = str(fields[key])
        match = existing.get(val)
        path = f"/sites/{self.site}/lists/{list_id}/items"
        if match:
            self.request("PATCH", f"{path}/{match['id']}/fields", json=fields)
            return match["id"]
        created = self.request("POST", path, json={"fields": fields})
        existing[val] = created
        return created["id"]


def scalar(value, typ):
    if value is None:
        return None
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if typ in ("Integer", "Real", "UnlimitedNatural"):
        return float(value)
    if typ == "Boolean":
        return value if isinstance(value, bool) else str(value).strip().lower() in ("true", "yes", "1")
    return str(value)


def deploy_schema(graph, model, config):
    ids = {cls: graph.ensure_list(cls) for cls in model["classes"]}
    for cls, attrs in model["classes"].items():
        graph.ensure_column(ids[cls], {"name": id_field(cls, config), "text": {},
                                            "required": True, "indexed": True,
                                            "enforceUniqueValues": True})
        for a in attrs:
            if a["type"] not in model["classes"]:
                graph.ensure_column(ids[cls], column_spec(a, model))
    for cls, attrs in model["classes"].items():
        for a in attrs:
            if a["type"] in model["classes"]:
                graph.ensure_column(ids[cls], column_spec(a, model, ids, config.get("Defaults", "id_suffix", fallback="_ID")))
    return ids


def import_data(graph, model, config, base, ids):
    sources = {}
    for cls in model["classes"]:
        if config.has_option(cls, "load_file"):
            sources[cls] = read_rows(resolve_file(base, config.get(cls, "load_file")))
            validate_rows(model, cls, sources[cls], config)
    index = {}
    for cls, list_id in ids.items():
        key = id_field(cls, config)
        existing = graph.items(list_id)
        index[cls] = {str(item["fields"][key]): item for item in existing
                      if item.get("fields", {}).get(key) is not None}
    # Phase 1: create/update scalar fields, preserve existing business identifiers.
    for spec in hierarchy_specs(model, config):
        if spec.cls in sources:
            report = validate_forest(sources[spec.cls], spec)
            if report['quarantined']:
                raise ValueError(f"Quarantined hierarchy nodes require manual resolution: {report['quarantined']}")
    for cls, rows in sources.items():
        key = id_field(cls, config)
        for row in rows:
            if not row.get(key):
                if config.get("Defaults", "id_strategy", fallback="uuid") != "uuid":
                    raise ValueError(f"Missing {key}; only uuid generation implemented")
                row[key] = str(uuid.uuid4())
            fields = {key: str(row[key]), "Title": str(row[key])}
            for a in model["classes"][cls]:
                if a["type"] not in model["classes"] and row.get(a["name"]) is not None:
                    fields[a["name"]] = scalar(row[a["name"]], a["type"])
            graph.upsert(ids[cls], fields, key, index[cls])
    # Refresh indices before applying lookups, including cyclic references.
    for cls, list_id in ids.items():
        key = id_field(cls, config)
        index[cls] = {str(item["fields"][key]): item for item in graph.items(list_id)
                      if item.get("fields", {}).get(key) is not None}
    for cls, rows in sources.items():
        key = id_field(cls, config)
        for row in rows:
            fields = {}
            for a in model["classes"][cls]:
                target = a["type"]
                value = row.get(a["name"])
                if target not in model["classes"]:
                    continue
                if value is None or value == "":
                    if any(spec.cls == cls and spec.parent_field == a["name"]
                           for spec in hierarchy_specs(model, config)):
                        fields[a["name"] + "LookupId"] = None
                    continue
                referenced = index[target].get(str(value))
                if not referenced:
                    raise ValueError(f"Unresolved foreign key {cls}.{a['name']}={value} -> {target}")
                fields[a["name"] + "LookupId"] = int(referenced["id"])
            if fields:
                graph.request("PATCH", f"/sites/{graph.site}/lists/{ids[cls]}/items/"
                              f"{index[cls][str(row[key])]['id']}/fields", json=fields)
    return sources, index


def upload_documents(graph, model, config, base, sources, ids):
    """Upload files <=4 MiB; match by business key or explicit filename column.

    Uses Graph drive item upload and then listItem fields metadata update.
    """
    reports = []
    for cls, rows in sources.items():
        if not config.has_option(cls, "load_dir"):
            continue
        folder = resolve_file(base, config.get(cls, "load_dir"))
        if not folder.is_dir():
            raise ValueError(f"Document directory missing: {folder}")
        library = config.get(cls, "library", fallback="Documents")
        libraries = graph.lists()
        if library not in libraries:
            raise ValueError(f"Document library {library!r} not found; create it in SharePoint first")
        library_id = libraries[library]["id"]
        drive = graph.request("GET", f"/sites/{graph.site}/lists/{library_id}/drive")
        drive_id = drive["id"]
        target_folder = folder.name
        folder_path = f"/drives/{drive_id}/root:/{quote(target_folder)}"
        try:
            graph.request("GET", folder_path)
        except RuntimeError as exc:
            if "404" not in str(exc):
                raise
            graph.request("POST", f"/drives/{drive_id}/root/children", json={
                "name": target_folder, "folder": {}, "@microsoft.graph.conflictBehavior": "fail"})
        for a in model["classes"][cls]:
            if a["type"] not in model["classes"]:
                graph.ensure_column(library_id, column_spec(a, model))
        key = id_field(cls, config)
        graph.ensure_column(library_id, {"name": key, "text": {}})
        strategy = config.get(cls, "document_match_strategy", fallback="filename_id")
        if strategy not in ("filename_id", "filename_column"):
            raise ValueError(f"Unsupported document matching strategy: {strategy}")
        filename_col = config.get(cls, "document_match_column", fallback="document_filename")
        for file in sorted(folder.iterdir()):
            if not file.is_file():
                continue
            if file.stat().st_size > 4 * 1024 * 1024:
                raise ValueError(f"File >4 MiB requires upload session (not implemented): {file}")
            matches = [r for r in rows if str(r.get(key)) == file.stem] if strategy == "filename_id" else [
                r for r in rows if str(r.get(filename_col)) == file.name]
            if len(matches) != 1:
                raise ValueError(f"Expected exactly one Excel match for {file.name}; got {len(matches)}")
            row = matches[0]
            url = f"/drives/{drive_id}/root:/{quote(target_folder)}/{quote(file.name)}:/content"
            item = graph.request("PUT", url, data=file.read_bytes(),
                                 headers={"Content-Type": "application/octet-stream"})
            list_item = graph.request("GET", f"/drives/{drive_id}/items/{item['id']}/listItem")
            fields = {key: str(row[key])}
            for a in model["classes"][cls]:
                if row.get(a["name"]) is None:
                    continue
                if a["type"] in model["classes"]:
                    # Do not write incorrect lookup values to library metadata.
                    raise ValueError(f"Document lookup metadata needs explicit library lookup mapping: {cls}.{a['name']}")
                fields[a["name"]] = scalar(row[a["name"]], a["type"])
            graph.request("PATCH", f"/sites/{graph.site}/lists/{library_id}/items/{list_item['id']}/fields", json=fields)
            reports.append({"class": cls, "file": file.name, "business_id": str(row[key]), "status": "uploaded"})
    return reports


def dashboard_data(model, config, sources, section):
    parts = section.split(".", 2)
    if len(parts) != 3:
        raise ValueError(f"Invalid dashboard section {section}")
    cls = parts[1]
    typ = config.get(section, "type").lower()
    field = config.get(section, "field", fallback=parts[2])
    if cls not in model["classes"]:
        raise ValueError(f"Unknown dashboard class {cls}")
    attr = next((a for a in model["classes"][cls] if a["name"] == field), None)
    if typ != "kpi" and not attr:
        raise ValueError(f"Unknown dashboard field {cls}.{field}")
    rows = sources.get(cls, [])
    if typ == "kpi":
        return {"type": typ, "title": config.get(section, "title", fallback=section),
                "value": len(rows)}
    if typ == "time" and attr["type"] not in ("Date", "DateTime"):
        raise ValueError(f"Time chart requires date field: {cls}.{field}")
    counts = Counter()
    for row in rows:
        value = row.get(field)
        if value is None or value == "":
            continue
        if typ == "time":
            d = date.fromisoformat(str(value)[:10])
            aggregation = config.get(section, "aggregation", fallback="month").lower()
            if aggregation == "year": label = f"{d.year}"
            elif aggregation == "quarter": label = f"{d.year}-Q{(d.month-1)//3+1}"
            elif aggregation == "week": label = f"{d.isocalendar().year}-W{d.isocalendar().week:02d}"
            elif aggregation == "day": label = d.isoformat()
            elif aggregation == "month": label = d.strftime("%Y-%m")
            else: raise ValueError(f"Invalid time aggregation {aggregation}")
        else:
            label = str(value)
        counts[label] += 1
    return {"type": typ, "title": config.get(section, "title", fallback=section),
            "labels": sorted(counts), "counts": [counts[x] for x in sorted(counts)]}


def write_dashboards(model, config, sources, output):
    output.mkdir(parents=True, exist_ok=True)
    charts = [dashboard_data(model, config, sources, s) for s in config.sections()
              if s.startswith("Dashboard.")]
    (output / "dashboard_data.json").write_text(json.dumps(charts, indent=2), encoding="utf-8")
    # No external JS dependencies: standalone offline HTML + inline SVG rendered by JS.
    template = '''<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>MBSE Dashboards</title><style>body{font:16px system-ui;margin:2rem;max-width:1000px;background:#f5f7fa;color:#172b4d}section{background:white;border-radius:12px;padding:1.4rem;margin:1rem 0;box-shadow:0 2px 8px #ccd}h1{color:#173a63}.bar{height:22px;background:#2776bc;margin:5px 0}small{color:#445}table{border-collapse:collapse}td,th{padding:7px;border-bottom:1px solid #ddd}svg{max-width:100%}</style><h1>MBSE Dashboards</h1><div id="root"></div><script>const charts=__DATA__;const root=document.getElementById('root');const colors=['#2563eb','#f97316','#16a34a','#9333ea','#dc2626','#0891b2'];for(const c of charts){const s=document.createElement('section');const h=document.createElement('h2');h.textContent=c.title;s.append(h);if(c.type==='kpi'){const p=document.createElement('p');p.textContent=c.value;s.append(p)}else{const total=c.counts.reduce((a,b)=>a+b,0);if(c.type==='pie'&&total){const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');svg.setAttribute('viewBox','0 0 250 250');let start=0;c.counts.forEach((n,i)=>{const frac=n/total;const r=100;const a=start*2*Math.PI-Math.PI/2;const b=(start+frac)*2*Math.PI-Math.PI/2;const x1=125+r*Math.cos(a),y1=125+r*Math.sin(a),x2=125+r*Math.cos(b),y2=125+r*Math.sin(b);const path=document.createElementNS('http://www.w3.org/2000/svg','path');path.setAttribute('d',frac===1?'M 125 25 A 100 100 0 1 1 124.99 25 Z':`M125 125 L${x1} ${y1} A100 100 0 ${frac>.5?1:0} 1 ${x2} ${y2} Z`);path.setAttribute('fill',colors[i%colors.length]);svg.append(path);start+=frac});s.append(svg)}const table=document.createElement('table');const header=document.createElement('tr');['Category / Period','Count','Percentage'].forEach(t=>{const th=document.createElement('th');th.textContent=t;header.append(th)});table.append(header);c.labels.forEach((label,i)=>{const tr=document.createElement('tr');[label,c.counts[i],total?(100*c.counts[i]/total).toFixed(1)+'%':'0%'].forEach(t=>{const td=document.createElement('td');td.textContent=t;tr.append(td)});table.append(tr)});s.append(table);if(c.type!=='pie'){c.labels.forEach((label,i)=>{const p=document.createElement('small');p.textContent=label+' ('+c.counts[i]+')';s.append(p);const b=document.createElement('div');b.className='bar';b.style.width=(total?100*c.counts[i]/Math.max(...c.counts):0)+'%';s.append(b)})}}root.append(s)}</script></html>'''
    (output / "dashboard.html").write_text(template.replace("__DATA__", json.dumps(charts).replace("<", "\\u003c")), encoding="utf-8")
    return charts


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("command", choices=["validate", "plan", "generate", "import-data", "upload-documents", "dashboards", "deploy", "sync"])
    ap.add_argument("--model", required=True)
    ap.add_argument("--config", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--output", default="output")
    args = ap.parse_args(argv)
    model = parse_puml(args.model)
    config, base = read_config(args.config)
    result = plan(model, config)
    specs = hierarchy_specs(model, config)
    if specs:
        result["hierarchies"] = {}
        for spec in specs:
            if config.has_option(spec.cls, "load_file"):
                rows = read_rows(resolve_file(base, config.get(spec.cls, "load_file")))
                validate_rows(model, spec.cls, rows, config)
                result["hierarchies"][spec.cls] = validate_forest(rows, spec)
                if result["hierarchies"][spec.cls]["quarantined"]:
                    raise ValueError(f"Hierarchy {spec.cls} has quarantined nodes")
            else:
                raise ValueError(f"Hierarchy {spec.cls} requires load_file for validation")
    if args.command in ("validate", "plan") or args.dry_run:
        print(json.dumps(result, indent=2))
        return 0
    output = Path(args.output)
    output.mkdir(parents=True, exist_ok=True)
    if args.command == "dashboards":
        sources = {cls: read_rows(resolve_file(base, config.get(cls, "load_file")))
                   for cls in model["classes"] if config.has_option(cls, "load_file")}
        charts = write_dashboards(model, config, sources, output)
        print(f"Created {len(charts)} offline dashboards in {output / 'dashboard.html'}")
        return 0
    specs = hierarchy_specs(model, config)
    preflight = {}
    for spec in specs:
        if not config.has_option(spec.cls, "load_file"):
            raise ValueError(f"Hierarchy {spec.cls} requires load_file for preflight validation")
        rows = read_rows(resolve_file(base, config.get(spec.cls, "load_file")))
        validate_rows(model, spec.cls, rows, config)
        preflight[spec.cls] = validate_forest(rows, spec)
        if preflight[spec.cls]['quarantined']:
            raise ValueError(f"Hierarchy {spec.cls} has quarantined nodes: {preflight[spec.cls]['quarantined']}")
    if preflight:
        (output / "hierarchy_validation.json").write_text(json.dumps(preflight, indent=2), encoding="utf-8")
    graph = Graph(config.get("SharePoint", "site_url"))
    ids = deploy_schema(graph, model, config)
    sources, index = {}, {}
    if args.command in ("import-data", "deploy", "sync"):
        sources, index = import_data(graph, model, config, base, ids)
    if args.command in ("upload-documents", "deploy", "sync"):
        if not sources:
            sources, index = import_data(graph, model, config, base, ids)
        reports = upload_documents(graph, model, config, base, sources, ids)
        (output / "uploads.json").write_text(json.dumps(reports, indent=2), encoding="utf-8")
    if args.command in ("deploy", "sync"):
        write_dashboards(model, config, sources, output)
    (output / "manifest.json").write_text(json.dumps({"lists": ids, "model": result}, indent=2), encoding="utf-8")
    print(f"Completed {args.command}; manifest: {output / 'manifest.json'}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (ValueError, RuntimeError, NotImplementedError, requests.RequestException) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
