"""Generic hierarchy configuration and directed-forest validation.

All validation uses business IDs, not SharePoint native item IDs.
Roots have depth 0; max_depth is inclusive.
"""
from __future__ import annotations
from dataclasses import dataclass
from typing import Any


@dataclass(frozen=True)
class HierarchySpec:
    cls: str
    parent_field: str
    id_field: str
    label_field: str
    title: str = 'Hierarchy'
    layout: str = 'Tree'
    orientation: str = 'TopDown'
    expand_level: int = 2
    allow_expand_collapse: bool = True
    show_root: bool = True
    show_node_count: bool = True
    show_search: bool = True
    show_tooltip: bool = True
    tooltip_fields: tuple[str, ...] = ()
    allow_multiple_roots: bool = True
    allow_orphans: bool = False
    max_depth: int = 20


def hierarchy_specs(model: dict, cfg: Any) -> list[HierarchySpec]:
    specs = []
    for section in cfg.sections():
        if not section.startswith('Dashboard.') or cfg.get(section, 'type', fallback='').lower() != 'hierarchy':
            continue
        parts = section.split('.', 2)
        if len(parts) != 3 or parts[1] not in model['classes']:
            raise ValueError(f'Invalid hierarchy dashboard section: {section}')
        cls = parts[1]
        parent = cfg.get(section, 'parent_field', fallback=parts[2])
        attrs = {a['name']: a['type'] for a in model['classes'][cls]}
        if attrs.get(parent) != cls:
            raise ValueError(f'{cls}.{parent} must be a self-referencing class attribute')
        key = cfg.get(section, 'id_field', fallback=cls + cfg.get('Defaults', 'id_suffix', fallback='_ID'))
        name_candidates = [n for n, typ in attrs.items() if typ == 'String' and n.endswith('_name')]
        label = cfg.get(section, 'label_field', fallback=name_candidates[0] if len(name_candidates) == 1 else '')
        if label not in attrs:
            raise ValueError(f'Hierarchy {cls}: specify an existing label_field')
        tips = tuple(x.strip() for x in cfg.get(section, 'tooltip_fields', fallback='').split(',') if x.strip())
        if any(t not in attrs for t in tips):
            raise ValueError(f'Hierarchy {cls}: invalid tooltip_fields')
        layout = cfg.get(section, 'layout', fallback='Tree')
        orientation = cfg.get(section, 'orientation', fallback='TopDown')
        if layout not in ('Tree', 'IndentedTree') or orientation not in ('TopDown', 'LeftRight'):
            raise ValueError(f'Hierarchy {cls}: unsupported layout/orientation')
        if not cfg.getboolean(section, 'detect_cycles', fallback=True):
            raise ValueError('Cycle detection cannot be disabled for hierarchies')
        depth = cfg.getint(section, 'max_depth', fallback=20)
        expanded = cfg.getint(section, 'expand_level', fallback=2)
        if depth < 0 or expanded < 0:
            raise ValueError('max_depth and expand_level must be nonnegative')
        specs.append(HierarchySpec(
            cls=cls, parent_field=parent, id_field=key, label_field=label,
            title=cfg.get(section, 'title', fallback=f'{cls} Hierarchy'),
            layout=layout, orientation=orientation, expand_level=expanded,
            allow_expand_collapse=cfg.getboolean(section, 'allow_expand_collapse', fallback=True),
            show_root=cfg.getboolean(section, 'show_root', fallback=True),
            show_node_count=cfg.getboolean(section, 'show_node_count', fallback=True),
            show_search=cfg.getboolean(section, 'show_search', fallback=True),
            show_tooltip=cfg.getboolean(section, 'show_tooltip', fallback=True),
            tooltip_fields=tips,
            allow_multiple_roots=cfg.getboolean(section, 'allow_multiple_roots', fallback=True),
            allow_orphans=cfg.getboolean(section, 'allow_orphans', fallback=False),
            max_depth=depth))
    return specs


def validate_forest(rows: list[dict], spec: HierarchySpec) -> dict:
    """Validate and return roots, depths, child counts and quarantined orphans.

    O(V+E) for one-parent forests; uses iterative walks to avoid recursion limits.
    """
    nodes: dict[str, dict] = {}
    for index, row in enumerate(rows, start=2):
        key = row.get(spec.id_field)
        if key is None or str(key).strip() == '':
            raise ValueError(f'{spec.cls} row {index}: missing {spec.id_field}')
        key = str(key).strip()
        if key in nodes:
            raise ValueError(f'{spec.cls}: duplicate business ID {key}')
        nodes[key] = row
    parents: dict[str, str | None] = {}
    orphans: list[str] = []
    for key, row in nodes.items():
        raw = row.get(spec.parent_field)
        parent = str(raw).strip() if raw is not None else ''
        if not parent:
            parents[key] = None
        elif parent == key:
            raise ValueError(f'{spec.cls}: self-parent {key}')
        elif parent not in nodes:
            if not spec.allow_orphans:
                raise ValueError(f'{spec.cls}: missing parent {parent} for {key}')
            orphans.append(key)
            parents[key] = parent
        else:
            parents[key] = parent
    # Orphans and descendants are quarantined, not treated as roots.
    quarantined = set(orphans)
    changed = True
    while changed:
        old_size = len(quarantined)
        quarantined.update(key for key, parent in parents.items() if parent in quarantined)
        changed = len(quarantined) != old_size
    valid = {key for key in nodes if key not in quarantined}
    state: dict[str, int] = {}
    depths: dict[str, int] = {}
    for start in valid:
        if state.get(start) == 2:
            continue
        path: list[str] = []
        pos: dict[str, int] = {}
        cursor: str | None = start
        while cursor is not None and cursor in valid and state.get(cursor) != 2:
            if cursor in pos:
                cycle = path[pos[cursor]:] + [cursor]
                raise ValueError(f'{spec.cls}: hierarchy cycle: {" -> ".join(cycle)}')
            pos[cursor] = len(path)
            path.append(cursor)
            cursor = parents[cursor]
        while path:
            node = path.pop()
            parent = parents[node]
            depths[node] = depths[parent] + 1 if parent in depths else 0
            if depths[node] > spec.max_depth:
                raise ValueError(f'{spec.cls}: {node} exceeds max_depth={spec.max_depth}')
            state[node] = 2
    roots = sorted(key for key in valid if parents[key] is None)
    if valid and not roots:
        raise ValueError(f'{spec.cls}: no root nodes')
    if len(roots) > 1 and not spec.allow_multiple_roots:
        raise ValueError(f'{spec.cls}: multiple roots: {roots}')
    counts = {key: 0 for key in valid}
    for key in valid:
        parent = parents[key]
        if parent in counts:
            counts[parent] += 1
    return {'roots': roots, 'depths': depths, 'direct_child_counts': counts,
            'quarantined': sorted(quarantined), 'valid_node_count': len(valid)}
