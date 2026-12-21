# PlantUML -> SharePoint + SPFx with Recursive Hierarchies

**Status:** Extended reference implementation. Python hierarchy validation and SPFx JSON export are locally tested. SPFx TypeScript source is provided but is **not** a prebuilt `.sppkg`, and live SharePoint integration has **not** been verified.

## New in this version

- A self-referencing UML attribute such as `organization_parent_organization : Organization` becomes a SharePoint self-lookup.
- `type = Hierarchy` in `conf.txt` explicitly activates directed-forest validation and hierarchical SPFx rendering.
- Validates duplicate IDs, missing parents, self-parent links, cycles, depth limits, and multiple-root policy.
- Supports unordered Excel rows with two-phase scalar-item creation followed by lookup resolution.
- Exports hierarchy configuration to JSON schema version 2 for the SPFx web part.
- Adds an SPFx tree renderer with expand/collapse, search, tooltip metadata, and child counts. `IndentedTree` uses the same nested list with less decoration; `Tree` uses connectors. `orientation` only changes styling in this prototype, not a full graph-layout algorithm.
- Retains pie, time, KPI, and bar-style chart support from the earlier version.

## Included files

- `python/main.py`: PlantUML parser, Graph client, SharePoint schema provisioning and imports.
- `python/hierarchy.py`: generic configuration parser and graph validator.
- `python/export_spfx_config.py`: exports chart and hierarchy declarations to SPFx JSON.
- `spfx/src/webparts/mbseDashboard/MbseDashboardWebPart.ts`: TypeScript SPFx source overlay.
- `spfx/src/webparts/mbseDashboard/MbseDashboardWebPart.manifest.json`: web part manifest.
- `examples/model.puml`, `examples/conf.txt`, `examples/Organization.xlsx`, `examples/GFI.xlsx`.
- `python/tests_hierarchy.py`: hierarchy tests.
- `mbse-dashboard-config.json`: generated example JSON.

## Offline validation

```bash
python -m pip install -r python/requirements.txt
PYTHONPATH=python pytest -q python/tests_hierarchy.py python/test_export.py
python python/main.py validate --model examples/model.puml --config examples/conf.txt
python python/main.py plan --model examples/model.puml --config examples/conf.txt
python python/export_spfx_config.py --model examples/model.puml --config examples/conf.txt --output mbse-dashboard-config.json
```

The included `Organization.xlsx` is intentionally **not in parent-first order**. It contains a hierarchy rooted at `ORG-001`, with `ORG-002` and `ORG-005` as children, `ORG-003` under `ORG-002`, and `ORG-004` under `ORG-003`.

## SharePoint provisioning

1. Replace the placeholder site URL in `examples/conf.txt`.
2. Register an Entra ID application with permissions for Graph list and column creation and item updates. Supply `SHAREPOINT_TENANT_ID`, `SHAREPOINT_CLIENT_ID`, and either `SHAREPOINT_CLIENT_SECRET` or certificate variables as documented in the original reference implementation.
3. Run `validate` and `plan` first. Use a dedicated test site.
4. Run:

```bash
python python/main.py generate --model examples/model.puml --config examples/conf.txt
python python/main.py import-data --model examples/model.puml --config examples/conf.txt
```

**Caution:** The Python implementation is additive and not transactional. It does not fully reconcile existing schema types or enforce all UML multiplicities. The hierarchy preflight validates workbook rows, not every pre-existing SharePoint record; a production importer should validate the combined effective dataset and read back the hierarchy after updates. Self-lookup Graph creation and lookup assignment must be integration-tested against the tenant. Stable business IDs must be supplied in Excel for repeatable imports.

## SPFx deployment

1. Export `mbse-dashboard-config.json` and upload it to the SharePoint site's **Site Assets** library.
2. Install a compatible Node.js and the Microsoft SPFx 1.24.1 generator (Heft-based).
3. Scaffold a **No JavaScript framework** web part named `MbseDashboard`:

```bash
npm install -g yo @microsoft/generator-sharepoint@1.24.1
mkdir mbse-dashboard-spfx
cd mbse-dashboard-spfx
yo @microsoft/sharepoint
```

4. Copy the included `.ts` and `.manifest.json` files into the generated `src/webparts/mbseDashboard/` folder, replacing the scaffold's web part and manifest. Retain the generator's build configuration.
5. Build and package:

```bash
npm install
npx heft build --production
npx heft package-solution --production
```

6. Upload the `.sppkg` from `sharepoint/solution/` to the tenant App Catalog, approve/install it as needed, and add the web part to a modern SharePoint page. The web part reads JSON from `SiteAssets/mbse-dashboard-config.json` and queries lists using the current user's permissions.

## Limitations

- **No Power BI** dependency.
- No `.sppkg` is included. The SPFx project must be scaffolded and built in a supported development environment. TypeScript has not been compiled against actual SPFx dependencies in this environment.
- The hierarchy UI uses an accessible nested tree/list with simple connectors, not a fully laid-out organizational chart. Deep hierarchies may need virtualized rendering; recursive DOM construction is not intended for extremely deep graphs.
- Orphans are reported and the importer refuses to mutate the site until they are resolved, even if `allow_orphans=true`. The validator can quarantine orphans for diagnostics.
- Existing document-upload limitations remain: files over 4 MiB and class-typed lookup metadata are not fully supported.
- `sync` is additive, not a full model-diff or rename-tracking engine.
- PlantUML syntax support is intentionally limited; explicit associations are parsed but class-typed attributes drive lookup creation.
- SPFx assumes model-derived internal SharePoint column names. Verify actual internal names in the tenant, especially if lists or columns predate the generator.
- No real-tenant authentication, provisioning, or dashboard deployment has been tested.

## Official references

- [Microsoft SPFx Heft toolchain](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/toolchain/sharepoint-framework-toolchain-rushstack-heft)
- [SPFx SharePoint REST integration](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/connect-to-sharepoint)
- [SPFx web part deployment](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/serve-your-web-part-in-a-sharepoint-page)
