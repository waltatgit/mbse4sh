"""Convert conf.txt dashboard sections into a SharePoint-hosted SPFx config JSON."""
import argparse
import json
from pathlib import Path
from main import parse_puml, read_config


def export(model_path, conf_path, output):
    model = parse_puml(model_path)
    config, _ = read_config(conf_path)
    charts = []
    supported = {'pie', 'time', 'bar', 'column', 'kpi', 'table'}
    for section in config.sections():
        if not section.startswith('Dashboard.'):
            continue
        _, cls, chart_name = section.split('.', 2)
        typ = config.get(section, 'type').lower()
        field = config.get(section, 'field', fallback=chart_name)
        if cls not in model['classes'] or typ not in supported:
            raise ValueError(f'Invalid dashboard: {section} ({typ})')
        attr = next((a for a in model['classes'][cls] if a['name'] == field), None)
        if typ != 'kpi' and attr is None:
            raise ValueError(f'Unknown field {cls}.{field}')
        if typ == 'time' and attr['type'] not in ('Date', 'DateTime'):
            raise ValueError(f'Time chart requires Date/DateTime: {cls}.{field}')
        target = attr['type'] if attr and attr['type'] in model['classes'] else None
        # Human-readable labels are resolved by the browser from the target list.
        charts.append({'list': cls, 'type': typ, 'field': field,
                       'title': config.get(section, 'title', fallback=chart_name),
                       'aggregation': config.get(section, 'aggregation', fallback='month'),
                       'lookupTarget': target,
                       'lookupKey': target + '_ID' if target else None,
                       'lookupDisplay': next((a['name'] for a in model['classes'][target]
                                              if a['name'].lower().endswith('_name')), None) if target else None})
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps({'schemaVersion': 1, 'charts': charts}, indent=2), encoding='utf-8')
    return charts


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('--model', required=True)
    ap.add_argument('--config', required=True)
    ap.add_argument('--output', default='mbse-dashboard-config.json')
    args = ap.parse_args()
    print(f'Exported {len(export(args.model,args.config,args.output))} dashboard definitions to {args.output}')
