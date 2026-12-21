from pathlib import Path
import json
from export_spfx_config import export
base = Path(__file__).resolve().parents[1] / 'examples'
def test_export(tmp_path):
    dest = tmp_path / 'config.json'
    charts = export(base/'model.puml', base/'conf.txt', dest)
    assert len(charts) == 2
    assert charts[0]['lookupTarget'] == 'Organization'
    assert charts[0]['lookupDisplay'] == 'organization_name'
    assert charts[1]['aggregation'] == 'month'
    assert json.loads(dest.read_text())['schemaVersion'] == 1
