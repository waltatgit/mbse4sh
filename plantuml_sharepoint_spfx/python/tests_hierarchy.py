from dataclasses import replace
from pathlib import Path
import json
import pytest
from hierarchy import HierarchySpec, hierarchy_specs, validate_forest
from main import parse_puml, read_config, read_rows
from export_spfx_config import export

BASE = Path(__file__).resolve().parents[1] / 'examples'

def fixture():
    model = parse_puml(BASE/'model.puml')
    config, _ = read_config(BASE/'conf.txt')
    spec = hierarchy_specs(model, config)[0]
    return model, config, spec, read_rows(BASE/'Organization.xlsx')

def test_hierarchy_and_unordered_rows():
    _, _, spec, rows = fixture()
    report = validate_forest(rows, spec)
    assert report['roots'] == ['ORG-001']
    assert report['depths']['ORG-004'] == 3
    assert report['direct_child_counts']['ORG-001'] == 2
    assert report['valid_node_count'] == 5

def test_self_parent():
    _, _, spec, rows = fixture()
    rows[0][spec.parent_field] = 'ORG-003'
    with pytest.raises(ValueError, match='self-parent'):
        validate_forest(rows, spec)

def test_cycle():
    _, _, spec, rows = fixture()
    rows[1][spec.parent_field] = 'ORG-004'
    with pytest.raises(ValueError, match='cycle'):
        validate_forest(rows, spec)

def test_missing_parent():
    _, _, spec, rows = fixture()
    rows[0][spec.parent_field] = 'ORG-999'
    with pytest.raises(ValueError, match='missing parent'):
        validate_forest(rows, spec)

def test_orphan_quarantine():
    _, _, spec, rows = fixture()
    rows[3][spec.parent_field] = 'ORG-999'
    report = validate_forest(rows, replace(spec, allow_orphans=True))
    assert report['quarantined'] == ['ORG-004']

def test_depth():
    _, _, spec, rows = fixture()
    with pytest.raises(ValueError, match='max_depth'):
        validate_forest(rows, replace(spec, max_depth=2))

def test_multiple_roots():
    _, _, spec, rows = fixture()
    rows[2][spec.parent_field] = None
    with pytest.raises(ValueError, match='multiple roots'):
        validate_forest(rows, replace(spec, allow_multiple_roots=False))

def test_duplicate_ids():
    _, _, spec, rows = fixture()
    rows[1][spec.id_field] = 'ORG-003'
    with pytest.raises(ValueError, match='duplicate'):
        validate_forest(rows, spec)

def test_export(tmp_path):
    charts = export(BASE/'model.puml', BASE/'conf.txt', tmp_path/'dash.json')
    assert len(charts) == 3
    assert charts[0]['parentField'] == 'organization_parent_organization'
    assert charts[0]['maxDepth'] == 20
    assert charts[1]['lookupTarget'] == 'Organization'
    assert json.loads((tmp_path/'dash.json').read_text())['schemaVersion'] == 2

def test_legacy_shorthand(tmp_path):
    p=tmp_path/'conf.txt'
    p.write_text('Organization.organization_parent_organization=Hierarchy\n')
    model = parse_puml(BASE/'model.puml')
    cfg,_ = read_config(p)
    specs=hierarchy_specs(model,cfg)
    assert specs[0].label_field == 'organization_name'
