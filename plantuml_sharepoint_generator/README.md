# PlantUML to SharePoint: Python reference implementation

**Status: functional reference implementation, not a complete production deployment.**

No Power BI is required. Python creates standalone HTML/SVG dashboards from the configured Excel records. They open locally in a browser. They are **not** automatically embedded in SharePoint modern pages or refreshed from live SharePoint data. For an embedded, live SharePoint dashboard, build/deploy an SPFx web part; this is not included.

## Supported

- PlantUML simple class blocks, enums, attributes and basic association declarations; unsupported syntax fails validation. Explicit associations are validated but **not materialized** unless represented as class-typed attributes.
- SharePoint generic lists and typed columns, business IDs, and single-value lookup columns via Microsoft Graph v1.0.
- Excel validation, upsert and foreign-key resolution by business ID.
- HTML pie, categorical bar, time, and KPI dashboards from Excel source data.
- Small-file uploads (<=4 MiB) to an existing document library, with filename-based Excel matching and scalar metadata. Document lookup metadata is **not implemented** and raises an error; files may already have uploaded when it raises. No upload sessions or rollback.
- Additive schema creation; existing columns are left untouched. `sync` is not a full model-diff engine.

## Not yet supported

- Arbitrary PlantUML syntax, package qualification, inheritance semantics, association-only lookup creation, multi-value lookups, model rename tracking, manifest-based file matching, sequential IDs, replace import, large uploads, full document lookup metadata, production-grade rollback, embedded SPFx dashboards, or live dashboard refresh.
- Required field/multiplicity enforcement beyond the business key.
- Full reconciliation of existing column definitions and schema changes.

**Warning:** `deploy` may make partial changes before failing. Always use a dedicated test site and run `plan` first. An `upload-documents` run may also upsert Excel list data.

## Install

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
pytest -q
```

## Offline example

```bash
python main.py validate --model examples/model.puml --config examples/conf.txt
python main.py plan --model examples/model.puml --config examples/conf.txt
python main.py dashboards --model examples/model.puml --config examples/conf.txt --output output
```

Open `output/dashboard.html` in a browser. Example workbook files are included.

## SharePoint setup

1. Create a Microsoft Entra ID app registration with Microsoft Graph **application** permissions appropriate to list creation, column management, item writes, and file uploads. For a test tenant, `Sites.Manage.All` plus `Sites.ReadWrite.All` can be used subject to admin consent; reduce scope for production and verify each endpoint.
2. Set `SHAREPOINT_TENANT_ID`, `SHAREPOINT_CLIENT_ID`, and either `SHAREPOINT_CLIENT_SECRET` or `SHAREPOINT_CERTIFICATE_PATH` and `SHAREPOINT_CERTIFICATE_THUMBPRINT`.
3. Replace the example site URL in `examples/conf.txt` with your actual site.
4. Create a document library named `Documents` if using the upload example.
5. Run on a non-production site first:

```bash
python main.py generate --model examples/model.puml --config examples/conf.txt
python main.py import-data --model examples/model.puml --config examples/conf.txt
```

`deploy` includes document upload, which is not complete for the GFI example because its organization metadata is a lookup. Use `generate`, `import-data`, and `dashboards` independently until the library lookup mapping is implemented.

## Security and caveats

No credentials are stored in the repository. Graph API payload acceptance and tenant permissions must be verified in your environment. The tool uses application permissions; apply least privilege and never run first against production. Missing Excel business IDs are generated as UUIDs in memory, but not written back to Excel: rerunning with blank IDs can create duplicates. **Populate stable business IDs in Excel before imports.**

The HTML dashboard is a static snapshot and does not use Power BI. To serve dashboards inside SharePoint pages with tenant identity and live data, the supported approach is a SharePoint Framework (SPFx) web part, requiring a separate build/deployment lifecycle.
