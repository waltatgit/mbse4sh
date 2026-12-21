import sys
from pathlib import Path
import pytest
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from main import parse_puml, read_config, plan, dashboard_data, validate_rows
ROOT = Path(__file__).resolve().parents[1] / 'examples'

def setup():
    return parse_puml(ROOT/'model.puml'), read_config(ROOT/'conf.txt')[0]

def test_parse():
    model, cfg = setup()
    assert set(model['classes']) == {'Organization','GFI','Project'}
    assert model['classes']['GFI'][2]['type'] == 'Organization'
    assert len(model['associations']) == 2
    assert plan(model,cfg)['lists'][1]['key'] == 'GFI_ID'

def test_bad_type(tmp_path):
    f=tmp_path/'bad.puml'
    f.write_text('@startuml\nclass A {\nx : Missing\n}\n@enduml')
    with pytest.raises(ValueError,match='Unknown type'):
        parse_puml(f)

def test_duplicate_ids():
    m,c=setup()
    with pytest.raises(ValueError,match='Duplicate'):
        validate_rows(m,'GFI',[{'GFI_ID':'1'},{'GFI_ID':'1'}],c)

def test_pie_and_time():
    m,c=setup()
    rows={'GFI':[{'gfi_organization_owner':'ORG-001','gfi_received_date':'2026-01-01'},
                 {'gfi_organization_owner':'ORG-001','gfi_received_date':'2026-01-10'},
                 {'gfi_organization_owner':'ORG-002','gfi_received_date':'2026-02-01'}]}
    pie=dashboard_data(m,c,rows,'Dashboard.GFI.Organization')
    assert pie['counts']==[2,1]
    ts=dashboard_data(m,c,rows,'Dashboard.GFI.Received')
    assert ts['labels']==['2026-01','2026-02']
    assert ts['counts']==[2,1]
