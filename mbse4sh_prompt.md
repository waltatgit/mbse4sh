# Prompt: PlantUML-Driven SharePoint Application Generator

## Role and objective

You are a senior Model-Based Systems Engineering (MBSE) architect, Python engineer, and Microsoft 365 integration specialist. Build a **complete, executable, production-oriented Python application** that transforms PlantUML class diagrams (`.puml`) into Microsoft SharePoint Lists, lookup relationships, document libraries with metadata, and interactive dashboards.

The PlantUML model is the authoritative information architecture. A `conf.txt` file controls data loading, document mapping, dashboards, authentication, and synchronization. The solution must be generic: **never hardcode class names such as GFI or Organization**.

Deliver working code, examples, tests, documentation, and a downloadable `plantuml_sharepoint_generator.zip`, not merely architecture or pseudocode.

## 1. Inputs

- `model.puml`: PlantUML class diagram with classes, attributes, primitive types, class-typed attributes, enumerations, associations, multiplicities, inheritance, packages, and supported defaults.
- `conf.txt`: configuration of SharePoint target, authentication, imports, document uploads, dashboard definitions, and sync policies.
- Excel workbooks and document directories referenced by the configuration.

### Example PlantUML

```plantuml
@startuml
class Organization {
  organization_name : String
  organization_type : OrganizationType
  organization_country : String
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
  gfi_status : String
  gfi_organization_owner : Organization
}
class Project {
  project_name : String
  project_start_date : Date
  project_organization : Organization
}
Organization "1" <-- "0..*" GFI
Organization "1" <-- "0..*" Project
@enduml
```

### Example configuration

```ini
[SharePoint]
site_url = https://tenant.sharepoint.com/sites/MBSE
auth_method = certificate
dry_run = true

[Defaults]
id_suffix = _ID
id_strategy = uuid
create_lookup_columns = true
create_dashboards = true

[Organization]
load_file = ~/Organization.xlsx
load_mode = upsert

[GFI]
load_file = ~/GFI.xlsx
load_dir = ~/input_dir
load_mode = upsert
document_match_strategy = filename_id

[Project]
load_file = ~/Project.xlsx
load_mode = upsert

[Dashboard.GFI.Organization]
type = Pie
field = gfi_organization_owner
title = GFI Distribution by Organization

[Dashboard.GFI.Received]
type = Time
field = gfi_received_date
aggregation = month
title = GFI Received Over Time

[Dashboard.GFI.Total]
type = KPI
metric = count
title = Total GFI Records
```

Also support legacy flat entries:

```text
GFI.gfi_organization_owner=Pie
GFI.gfi_received_date=Time
GFI.load_file=~/GFI.xlsx
GFI.load_dir=~/input_dir
```

Both formats must yield equivalent internal configurations.

## 2. PlantUML parser and intermediate model

Implement a tokenizer/grammar-based parser for a **documented subset** of PlantUML class-diagram syntax; do not rely solely on brittle regular expressions. Parse classes, attributes, types, enumerations, packages, class references, associations and end multiplicities, and generalizations. Validate duplicates, missing references, ambiguous associations, and unsupported constructs. Do not silently discard schema-relevant syntax.

PlantUML has no standard persistent `xmi:id`. Use qualified element names by default and support explicit stable IDs through a documented annotation convention or external manifest. Persist mappings of model element identifier, qualified name, SharePoint list/column IDs, internal column names, transformation version, and last sync. Treat ambiguous renames as review-required rather than delete-and-recreate.

Normalize class-typed attributes and explicit associations into one relationship model. If they describe the same relationship, generate **one** lookup, not two. If ownership or lookup-column naming cannot be inferred unambiguously, require configuration.

## 3. SharePoint schema generation

- Create one SharePoint List for each eligible concrete UML class.
- Generate columns for class attributes, preserving names when possible and resolving SharePoint reserved names and collisions.
- Add a unique, mandatory custom business identifier `<ClassName>_ID` to each list, e.g. `GFI_ID`, `Organization_ID`. Do **not** replace SharePoint's built-in numeric `ID`.
- Support ID strategies `uuid` (default), `sequential`, and `excel_column`; preserve configured existing IDs across upserts.
- Keep business IDs mapped to native SharePoint item IDs.

Default type mappings:

| PlantUML type | SharePoint type |
|---|---|
| String | Single line of text |
| Integer, Real, UnlimitedNatural | Number |
| Boolean | Yes/No |
| Date | Date |
| DateTime | Date and Time |
| Enumeration | Choice |
| URI | Hyperlink |
| Text | Multiple lines of text |
| Class reference | Lookup |

Respect supported requiredness, defaults, descriptions, and multiplicities. Report unsupported types and allow explicit overrides rather than silently coercing them.

### Lookup relationships

For `GFI.gfi_organization_owner : Organization`, create a `GFI` Lookup column targeting the `Organization` list. Resolve the `Organization_ID` business value from Excel to the **internal SharePoint item ID** used by the lookup.

- `0..1`: optional single lookup.
- `1`: required single lookup.
- `0..*`: multivalue lookup.
- `1..*`: multivalue lookup plus application-level minimum-count validation.
- Many-to-many: optionally use junction lists, configurable per association.

Create lists before lookup columns. Import base records before resolving lookup values. Validate missing targets and never fabricate referenced records without explicit permission.

## 4. Excel imports

`GFI.load_file=~/GFI.xlsx` means the workbook populates the `GFI` list. Use `openpyxl`; validate column names, types, required fields, unique business IDs, dates, enumerations, and references. Support `insert`, `update`, `upsert` (default), and `replace`. Require an explicit destructive-operation flag for `replace`.

Example `GFI.xlsx`:

| GFI_ID | gfi_name | gfi_received_date | gfi_organization_owner |
|---|---|---|---|
| GFI-001 | Technical Report | 2026-01-10 | ORG-001 |
| GFI-002 | Design Specification | 2026-01-15 | ORG-002 |

Example `Organization.xlsx`:

| Organization_ID | organization_name |
|---|---|
| ORG-001 | NASA |
| ORG-002 | ESA |

Imports must be idempotent. Produce row-level validation and import reports, including unresolved foreign keys.

## 5. Document uploads and metadata

`GFI.load_dir=~/input_dir` means upload files from that directory into a configurable SharePoint document library, by default under a folder named `input_dir`. Support PDF, Word, Excel, and other supported file types, preserving filenames.

Document metadata must reflect the associated **GFI UML attributes and the corresponding Excel record**. For example, `GFI-001.pdf` matches `GFI_ID=GFI-001` under `filename_id` strategy, and receives `gfi_name`, `gfi_received_date`, `gfi_organization_owner`, etc. Resolve lookup metadata to native SharePoint item IDs where supported.

Support configurable matching strategies:

- `filename_id`: filename stem matches business ID.
- `filename_column`: a named Excel column supplies filename.
- `manifest`: an explicit mapping workbook maps filename to business ID.

Reject or report ambiguous/unmatched documents; never guess metadata. Create folders and library columns as needed; support safe overwrite policy, deduplication, retries, large-file upload sessions, and upload reports. Preserve traceability from PlantUML class to list item to uploaded document.

## 6. Configuration-driven dashboards

Parse chart declarations generically, without class-specific code:

- `GFI.gfi_organization_owner=Pie`: display counts and percentages of GFI records by owning Organization, using readable organization names, not internal lookup IDs.
- `GFI.gfi_received_date=Time`: display number of GFI records received per period; default monthly, with day/week/month/quarter/year options. Distinguish period count (default) from cumulative count.
- Support `Pie`, `Bar`, `Column`, `Time`, `KPI`, `Table`, and `StackedBar` through extensible providers.

Validate that the attribute type supports the selected chart. Build an abstraction layer with **at least one fully implemented, SharePoint-compatible dashboard backend**, such as Power BI embedded in SharePoint or a deployable SPFx component. Python orchestrates provisioning; additional frontend/build artifacts are permitted where required.

Verify current platform API capabilities. Do not assume Microsoft Graph can directly create arbitrary SharePoint charts. For Power BI, document workspace, semantic model, refresh, embedding, licensing, and permissions. For SPFx, provide the component and build/deployment steps. Never claim successful dashboard deployment unless it was deployed and access-tested; mocked tests are not live deployment.

## 7. Authentication and APIs

Use Microsoft Entra ID and least privilege. Prefer certificate-based app authentication, managed identity where applicable, and optional interactive delegated authentication for development. No secrets in source code. Support environment variables such as:

```text
SHAREPOINT_TENANT_ID
SHAREPOINT_CLIENT_ID
SHAREPOINT_CERTIFICATE_PATH
SHAREPOINT_CERTIFICATE_PASSWORD
```

Use Microsoft Graph where supported and SharePoint REST for operations that require it. Document registration, scopes/application permissions, admin consent, site-level access, limitations, and necessary Power BI permissions. Respect throttling and retry guidance.

## 8. Model-driven synchronization

The PlantUML model remains the schema authority. Detect new, removed, renamed, and modified classes, attributes, enumerations, multiplicities, and relationships. Default to **additive, non-destructive synchronization**:

```ini
[Sync]
mode = additive
allow_delete = false
allow_type_change = false
```

Preserve existing data, documents, and business IDs. Require explicit approval for destructive operations or incompatible type changes. Compare persisted stable model identifiers and SharePoint resource identifiers, not just display names.

## 9. Execution phases

1. Validate configuration, paths, and credentials prerequisites.
2. Parse and validate PlantUML into an intermediate model.
3. Inspect existing SharePoint resources and create a transformation plan.
4. Create lists, identifiers, primitive/choice columns, and lookup columns.
5. Validate and upsert Excel records; resolve lookup references.
6. Create folders/libraries, upload documents, and populate metadata.
7. Generate, deploy, and validate configured dashboards.
8. Produce JSON and Markdown execution reports and a traceability manifest.

Every modifying command must offer `--dry-run` and make no SharePoint changes in that mode. Design operations to be repeatable and recoverable after partial failure.

## 10. Suggested project structure

```text
plantuml_sharepoint/
├── main.py
├── model.puml
├── conf.txt
├── pyproject.toml
├── requirements.txt
├── README.md
├── plantuml/
│   ├── parser.py
│   ├── tokenizer.py
│   ├── model.py
│   ├── validator.py
│   ├── type_mapper.py
│   └── relationship_resolver.py
├── config/
│   ├── parser.py
│   └── validator.py
├── sharepoint/
│   ├── authentication.py
│   ├── client.py
│   ├── list_manager.py
│   ├── column_manager.py
│   ├── lookup_manager.py
│   ├── item_manager.py
│   ├── document_manager.py
│   └── schema_sync.py
├── excel/
│   ├── reader.py
│   ├── validator.py
│   └── importer.py
├── dashboards/
│   ├── dashboard_manager.py
│   ├── chart_definitions.py
│   └── providers/
│       ├── base.py
│       └── powerbi.py
├── transformation/
│   ├── engine.py
│   ├── planner.py
│   ├── manifest.py
│   └── validator.py
├── reporting/
│   ├── logger.py
│   └── report_generator.py
└── tests/
    ├── test_plantuml_parser.py
    ├── test_type_mapper.py
    ├── test_relationships.py
    ├── test_excel_import.py
    ├── test_document_upload.py
    ├── test_dashboards.py
    └── test_sync.py
```

Use Python 3.11+, type hints, structured logging, explicit exceptions, and pinned dependencies. Candidate libraries include `lxml` (if needed), `pydantic`, `openpyxl`, `msal`, `requests`, and `pytest`.

## 11. CLI

Implement:

```bash
python main.py validate --model model.puml --config conf.txt
python main.py plan --model model.puml --config conf.txt
python main.py generate --model model.puml --config conf.txt
python main.py import-data --model model.puml --config conf.txt
python main.py upload-documents --model model.puml --config conf.txt
python main.py dashboards --model model.puml --config conf.txt
python main.py deploy --model model.puml --config conf.txt
python main.py sync --model model.puml --config conf.txt
```

All modifying commands accept `--dry-run`.

## 12. Reliability and testing

Handle malformed PlantUML, unsupported syntax, invalid config, missing files, invalid Excel columns/types, duplicate IDs, unresolved foreign keys, ambiguous file matches, authentication failures, permissions, throttling, network errors, dashboard failures, and partial deployments. Use structured errors, bounded exponential backoff, checkpoints, and safe reruns.

Automated tests must cover:

- Class/attribute parsing and generated columns.
- Enumeration-to-choice mapping.
- Class-typed attributes and explicit associations, including deduplication.
- Cardinality and mandatory-field validation.
- Business-ID uniqueness and internal lookup resolution.
- Excel upsert idempotency and invalid references.
- Document matching and metadata correctness.
- Pie count/percentage and time-bucket aggregations.
- Dashboard configuration validation.
- Repeated deployment and additive synchronization.
- Invalid PlantUML and unsupported constructs.

Mock external APIs in unit tests; use a dedicated test site for optional integration tests. Never perform destructive integration tests against production.

## 13. Required deliverables

1. Complete executable Python source code for every required module, not placeholders.
2. Valid `model.puml` with Organization, GFI, and Project.
3. Documented `conf.txt` including modern and legacy syntax.
4. Example `Organization.xlsx`, `GFI.xlsx`, and `Project.xlsx` with consistent references.
5. Functional SharePoint provisioning, import, and document-upload implementation.
6. One implemented dashboard provider with its necessary deployable artifacts.
7. Automated tests and results.
8. `README.md` with setup, Entra ID registration, permissions, deployment, and troubleshooting.
9. JSON and Markdown execution reports.
10. Traceability matrix linking PlantUML elements, SharePoint resources, Excel sources, document metadata, and dashboards.
11. Packaged `plantuml_sharepoint_generator.zip` containing all project artifacts.

## 14. Acceptance criteria

- [ ] PlantUML class model parses with documented supported syntax.
- [ ] Supported classes become SharePoint Lists.
- [ ] Attributes become correctly typed columns.
- [ ] Every list has a unique, required `<ClassName>_ID` business key.
- [ ] Class references become functioning lookup columns without duplication.
- [ ] Excel data imports and reruns without duplicates.
- [ ] Foreign keys resolve correctly or yield actionable errors.
- [ ] Documents upload and receive metadata from explicitly matched Excel rows.
- [ ] Pie dashboards display correct counts and percentages.
- [ ] Time dashboards display correct time-bucket counts.
- [ ] Dashboard deployment and accessibility are verified when live access exists.
- [ ] Synchronization preserves data by default.
- [ ] Reports and traceability manifest are produced.
- [ ] Tests and deployment documentation are included.

## 15. Instructions to the coding LLM

1. Present a concise architecture and explicitly choose supported PlantUML syntax, APIs, authentication, and dashboard backend.
2. Implement the complete project, including parser, intermediate model, provisioning, imports, uploads, dashboards, synchronization, and CLI.
3. Generate example inputs and automated tests; run tests and fix failures.
4. Provide real deployment steps and clearly distinguish mocked results from live SharePoint verification.
5. Package all deliverables into `plantuml_sharepoint_generator.zip` and provide a download link.
6. Do not stop after an outline or project skeleton. If live credentials or permissions are unavailable, complete the locally testable implementation and state precisely what remains unverified.

**Final objective:** A reusable, model-driven solution in which changing the PlantUML model changes the SharePoint information architecture, while changing `conf.txt` changes imports, document mapping, and dashboards without changing Python source code.
