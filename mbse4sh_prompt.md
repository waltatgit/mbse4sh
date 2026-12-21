# Implementation Prompt: PlantUML-Driven SharePoint Lists and SPFx Dashboards, Including Hierarchies

## Role and deliverable

Act as a senior MBSE architect, Python engineer, Microsoft Graph/SharePoint specialist, and SharePoint Framework (SPFx) developer. Build a **generic, executable model-driven application** that converts a PlantUML class diagram into SharePoint Lists, imports Excel records, uploads documents with model-derived metadata, and creates **live dashboards embedded in SharePoint through SPFx, without Power BI**. Provide a complete source repository, tests, sample files, deployment documentation, and a ZIP. Do not provide only pseudocode or scaffolding. Never hardcode the illustrative `Organization` or `GFI` names.

The **PlantUML model** defines the information architecture. **`conf.txt`** defines data sources, document associations, dashboard types and display options. **Python** validates and provisions the backend; **SPFx** retrieves current SharePoint data using the signed-in user's access and renders interactive charts. Clearly distinguish locally tested code, tenant-tested code, and incomplete functionality.

## 1. Inputs and example UML model

Accept `model.puml`, `conf.txt`, Excel workbooks and optional document directories. Support a documented PlantUML class-diagram subset, with explicit errors for unsupported syntax. The following example must be supported:

```plantuml
@startuml
class Organization {
    organization_name : String
    organization_type : OrganizationType
    organization_country : String
    organization_parent_organization : Organization
}
enum OrganizationType {
    Government
    Industry
    Academic
}
class GFI {
    gfi_name : String
    gfi_description : String
    gfi_received_date : Date
    gfi_organization_owner : Organization
}
Organization "0..1" <-- "0..*" Organization : parent-child
Organization "1" <-- "0..*" GFI
@enduml
```

`Organization.organization_parent_organization : Organization` is a **self-referencing class-typed attribute**. It represents a parent link when explicitly configured as a hierarchy. Do **not** infer that all self-references are hierarchical: some may mean predecessor, dependency, or other semantics. An explicit association that duplicates a class-typed attribute must not generate a duplicate lookup column. The parser must reject ambiguous association ownership or require a mapping.

## 2. Transformation rules

1. Create one SharePoint List for each eligible UML class. Map primitive attributes to text, number, Boolean, date/time, and hyperlink columns; enumerations to Choice; class-typed attributes to Lookup columns.
2. Create a mandatory, unique **business key** `<ClassName>_ID` (for example, `Organization_ID` and `GFI_ID`) separate from SharePoint's native numeric `ID`.
3. Store a mapping from UML qualified name or optional persistent model identifier to SharePoint list ID, internal column name, and SharePoint item ID. Preserve existing identifiers on reruns.
4. Resolve Excel foreign keys by business key to native SharePoint item IDs. Create lists, then columns, then base records, then lookup assignments so forward references and recursive references work regardless of Excel row order.
5. Respect supported optionality and multiplicity; report unsupported UML types or constraints rather than silently coercing them.
6. Make schema generation idempotent. Default to additive synchronization, preserving existing records and documents. Report renames and potentially destructive changes for explicit review.

### Recursive relationship handling

For `Organization.organization_parent_organization`, create a **single-value Lookup column in the Organization list targeting that same list**. The value is optional for root nodes. The SharePoint lookup stores the native parent item ID; Excel contains the parent's `Organization_ID` business key. An organization may have zero or one parent and zero or more children. Multiple roots are permitted when configured. The application must support arbitrary import order and multiple hierarchy levels.

## 3. Hierarchy semantics and validation

Implement a reusable hierarchy validator independent of `Organization`. A hierarchy is a **directed forest** of records with a maximum of one parent per node. Validate:

- Every nonempty parent key resolves to an existing record (unless an explicit orphan policy permits reporting and quarantining the record).
- A record cannot reference itself as its parent.
- There are no directed cycles, including multi-node cycles. Use a linear-time graph traversal or equivalent algorithm; report the exact cycle path.
- Business IDs are unique; parent values use the same identifier type.
- Root count follows `allow_multiple_roots`; zero roots in a nonempty forest indicates invalid data.
- Depth does not exceed optional `max_depth`; document whether roots are depth 0 or 1 and apply consistently.
- Missing/blank parents are roots, not errors. Missing referenced parents are orphans and must not be silently shown as roots.
- Do not confuse a SharePoint lookup ID with the model business key.

**Perform hierarchy validation before any live import or mutation.** Prefer an all-record preflight pass, followed by two-phase item creation and parent-lookup assignment. Validate again after import by reading back the resulting SharePoint items. Produce row-level and graph-level error reports. Never delete or reparent nodes silently.

### Example Excel data

`Organization.xlsx`:

| Organization_ID | organization_name | organization_type | organization_parent_organization |
|---|---|---|---|
| ORG-001 | NASA | Government | *(blank)* |
| ORG-002 | Johnson Space Center | Government | ORG-001 |
| ORG-003 | Engineering Directorate | Government | ORG-002 |
| ORG-004 | Flight Systems Division | Government | ORG-003 |
| ORG-005 | Kennedy Space Center | Government | ORG-001 |

`GFI.xlsx`:

| GFI_ID | gfi_name | gfi_received_date | gfi_organization_owner |
|---|---|---|---|
| GFI-001 | Technical Report | 2026-01-10 | ORG-003 |
| GFI-002 | Design Specification | 2026-02-15 | ORG-005 |

## 4. Configuration format

Support modern INI sections and original dotted syntax. The shorthand:

```ini
Organization.organization_parent_organization=Hierarchy
GFI.gfi_organization_owner=Pie
GFI.gfi_received_date=Time
GFI.load_file=~/GFI.xlsx
GFI.load_dir=~/input_dir
```

must normalize to the same internal representation as the expanded configuration. For hierarchy shorthand, infer `parent_field` from the left-hand attribute, `id_field` from `<ClassName>_ID`, and `label_field` from a unique appropriate string name attribute if unambiguous; otherwise require explicit `label_field`.

### Recommended `conf.txt`

```ini
[SharePoint]
site_url = https://tenant.sharepoint.com/sites/MBSE
auth_method = certificate

[Defaults]
id_suffix = _ID
id_strategy = uuid
sync_mode = additive
allow_delete = false

[Organization]
load_file = ~/Organization.xlsx
load_mode = upsert

[GFI]
load_file = ~/GFI.xlsx
load_dir = ~/input_dir
load_mode = upsert
document_match_strategy = filename_id

[Dashboard.Organization.Hierarchy]
type = Hierarchy
title = Organizational Hierarchy
parent_field = organization_parent_organization
id_field = Organization_ID
label_field = organization_name
layout = Tree
orientation = TopDown
expand_level = 2
allow_expand_collapse = true
show_root = true
show_node_count = true
show_search = true
show_tooltip = true
tooltip_fields = organization_name, organization_type, organization_country
allow_multiple_roots = true
detect_cycles = true
allow_orphans = false
max_depth = 20

[Dashboard.GFI.Organization]
type = Pie
field = gfi_organization_owner
title = GFI Distribution by Organization

[Dashboard.GFI.Received]
type = Time
field = gfi_received_date
aggregation = month
title = GFI Received Over Time
```

**Configuration semantics:**

| Key | Required? | Meaning |
|---|---|---|
| `type=Hierarchy` | Yes | Explicitly treats the recursive relationship as a hierarchy |
| `parent_field` | Yes | Self-referencing class-typed attribute |
| `id_field` | Yes, defaultable | Stable business key for node identity |
| `label_field` | Yes | Readable node label |
| `layout` | Optional | `Tree` (default), `IndentedTree`; `Sunburst` may be a documented extension |
| `orientation` | Optional | `TopDown`, `LeftRight` for `Tree` |
| `expand_level` | Optional | Initially expanded levels; default 2 |
| `allow_expand_collapse` | Optional | Interactive node toggles; default true |
| `show_root` | Optional | Show root nodes; default true |
| `show_node_count` | Optional | Show direct child count; define semantics explicitly |
| `show_search` | Optional | Search labels; preserve ancestor path to matches |
| `show_tooltip`, `tooltip_fields` | Optional | Additional model-derived metadata |
| `allow_multiple_roots` | Optional | Whether more than one root is valid; default true |
| `detect_cycles` | Required behavior | Must be true for hierarchical imports; cannot disable safety validation |
| `allow_orphans` | Optional | Default false; if true, report/quarantine orphans rather than inventing parent links |
| `max_depth` | Optional | Positive maximum hierarchy depth, e.g., 20 |

Validate that `parent_field` references the **same** UML class and that `id_field`, `label_field`, and `tooltip_fields` exist in the model. Reject invalid combinations or unsupported layout values. Keep validation rules separate from visualization preferences.

## 5. SPFx dashboards without Power BI

Use SharePoint Framework with TypeScript, SPHttpClient, and a browser-based rendering library or accessible native SVG/HTML. The SPFx web part shall read a JSON configuration generated from `conf.txt` and uploaded to SharePoint Site Assets. It must query **live SharePoint Lists**, respect the signed-in user's permissions, handle pagination and throttling, and display actionable errors. Do not claim SPFx can be built or deployed by Python alone; provide the full SPFx source, generator integration, Heft build instructions, and `.sppkg` packaging instructions.

Implement:

- `Hierarchy`: load records, resolve self-lookup IDs, build the forest, render an interactive **Tree** with expand/collapse, search, configurable labels/tooltips, multiple roots, and node counts. Implement `IndentedTree` as an alternate layout. Clearly distinguish root nodes from orphans. Handle empty lists, large hierarchies, and missing permissions gracefully. Avoid infinite recursion and DOM injection; escape user-provided text.
- `Pie`: counts and percentages of GFI by readable organization name, not lookup ID.
- `Time`: counts per day/week/month/quarter/year, default monthly; distinguish period counts from cumulative counts.
- `Bar`, `Column`, `KPI`, and `Table` as generic types. Document unsupported visualization types.

**Hierarchy is not a pie chart** and must not be treated as a simple grouping. Its graph structure and interactive navigation are essential. If an organization has children and grandchildren, the UI must preserve all parent-child levels.

## 6. Excel imports and document uploads

Read workbooks with `openpyxl`; validate headers, data types, required fields, enumerations, business-key uniqueness, and cross-list references. Support `insert`, `update`, `upsert` (default), and guarded `replace` modes. Persist generated IDs or require supplied stable IDs to prevent duplicate reruns. Import in phases to resolve forward and cyclic lookup dependencies, while rejecting cycles for relationships explicitly configured as hierarchical.

For `GFI.load_dir=~/input_dir`, upload files to a configurable SharePoint document library/folder. Match documents to Excel rows by `filename_id`, `filename_column`, or explicit manifest. Apply class-derived scalar and lookup metadata, including correct native lookup IDs. Report unmatched files, duplicates, and failures; support large uploads and safe retries. Do not silently substitute guessed metadata.

## 7. Authentication, security, and synchronization

Use Microsoft Entra ID app authentication for Python with certificate or managed identity where supported, and use SPFx's authenticated SharePoint client context for dashboard reads. No embedded secrets. Document permissions, administrative consent, SharePoint site access, and App Catalog requirements. Use Microsoft Graph v1.0 and SharePoint REST only for supported operations. Respect API throttling.

Maintain a transformation manifest for model-to-SharePoint traceability. Synchronize additively by default; preserve existing records and documents. Require explicit approval for destructive changes. Treat potentially renamed PlantUML elements as ambiguous unless stable identifiers establish continuity. Run hierarchy validation whenever a parent relationship or relevant Excel source changes.

## 8. CLI and execution sequence

Provide the commands:

```bash
python main.py validate --model model.puml --config conf.txt
python main.py plan --model model.puml --config conf.txt
python main.py generate --model model.puml --config conf.txt
python main.py import-data --model model.puml --config conf.txt
python main.py upload-documents --model model.puml --config conf.txt
python main.py export-spfx --model model.puml --config conf.txt
python main.py deploy --model model.puml --config conf.txt
python main.py sync --model model.puml --config conf.txt
```

All modifying commands must support `--dry-run`. Validate PlantUML, configuration, workbook data, and hierarchy graphs before mutation. Create lists and columns, create scalar records, assign lookup IDs, upload documents and metadata, export dashboard JSON, then build/deploy the SPFx package through the documented toolchain. Report what is and is not automated.

## 9. Tests and acceptance criteria

Provide automated unit tests and mocked integration tests for:

1. PlantUML parsing, self-referencing attribute detection, and association deduplication.
2. Correct creation of a self-lookup on `Organization`, including nullable roots.
3. Unordered Excel imports and multilevel parent resolution.
4. Self-parent detection, missing parent detection, duplicate keys, two-node and longer cycles, excessive depth, and multiple-root policy.
5. Valid hierarchical forest construction, root identification, and child counts.
6. SPFx tree expand/collapse, search, tooltips, alternate layout, and accessibility.
7. Pie and time aggregation, including readable lookup labels.
8. Idempotent imports, safe additive schema updates, and document metadata mapping.
9. Invalid configuration, missing permissions, throttling, and partial-failure reporting.

Demonstrate the `Organization` hierarchy with the sample workbook and show that `ORG-003` is a child of `ORG-002`, which is a child of `ORG-001`, and that `ORG-005` is another child of `ORG-001`. Verify the `GFI` pie and time charts against the example rows. Test with an isolated SharePoint site when credentials are available; otherwise report mocked results as mocked.

## 10. Required deliverables

Deliver a ZIP containing complete Python source, PlantUML parser, hierarchy validator, SharePoint client, Excel/document importers, SPFx web part source, dashboard JSON exporter, sample `model.puml`, `conf.txt`, Excel files, automated tests, traceability manifest/report generation, and a `README.md` explaining Entra ID registration, permissions, SPFx scaffolding/build, App Catalog deployment, and limitations. Do not present a TypeScript overlay as a prebuilt `.sppkg`. Clearly state any feature not implemented or not verified in a real tenant.

**Final objective:** Model-driven SharePoint lists and live SPFx dashboards, including reusable, validated recursive hierarchies, controlled entirely through PlantUML and `conf.txt` rather than hardcoded class-specific code.
