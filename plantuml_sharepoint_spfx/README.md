# PlantUML -> SharePoint with SPFx dashboards (no Power BI)

This variant uses **Python for model-driven SharePoint list generation and Excel imports**, and **SharePoint Framework (SPFx) for live dashboards on modern SharePoint pages**.

## What is included

- `python/main.py`: Python reference generator (lists, columns, Excel imports, lookup IDs; see limitations below).
- `python/export_spfx_config.py`: generates dashboard JSON from the same PlantUML model and `conf.txt`.
- `spfx/src/webparts/mbseDashboard/MbseDashboardWebPart.ts`: SPFx TypeScript web part reading live SharePoint REST list items via `SPHttpClient`.
- `spfx/src/webparts/mbseDashboard/MbseDashboardWebPart.manifest.json`: web part manifest for a generated SPFx project.
- `examples/`: PlantUML model, config and sample workbooks.

**The SPFx files are source overlays, not a complete generated SPFx scaffold or `.sppkg`.** Scaffold a supported project with Microsoft's generator and copy these files into it. The SharePoint App Catalog and deployment permissions are required. No tenant deployment or SPFx compilation was performed here.

## Architecture

1. PlantUML -> Python parser -> SharePoint Lists/columns/lookup relationships.
2. Excel -> Python importer -> SharePoint List items.
3. `conf.txt` -> Python `export_spfx_config.py` -> `mbse-dashboard-config.json`.
4. Upload JSON to the **Site Assets** library of the same SharePoint site.
5. SPFx web part -> SharePoint REST using signed-in user's access -> live list items -> SVG pie charts, bar/time distributions, KPIs, and tabular counts.

SPFx reads current SharePoint data on each web part render, not a static Excel snapshot. Users must have permission to read the lists. The web part does not bypass SharePoint permissions.

## Generate dashboard configuration

```bash
python -m pip install -r python/requirements.txt
python python/export_spfx_config.py \
  --model examples/model.puml \
  --config examples/conf.txt \
  --output mbse-dashboard-config.json
```

Upload `mbse-dashboard-config.json` to the site's **Site Assets** library. For a site at `https://tenant.sharepoint.com/sites/MBSE`, the expected URL is:

`https://tenant.sharepoint.com/sites/MBSE/SiteAssets/mbse-dashboard-config.json`

The web part's `configUrl` property defaults to `SiteAssets/mbse-dashboard-config.json`, relative to the current web URL. Change it in the manifest or in the web part's properties JSON if needed.

## Create and package the SPFx web part

Microsoft's current SPFx 1.24.1 generator uses the **Heft** toolchain. Install the compatible Node.js version (Node.js 26 LTS recommended by Microsoft for new 1.24 projects) and generator:

```bash
npm install -g yo @microsoft/generator-sharepoint@1.24.1
mkdir mbse-dashboard-spfx
cd mbse-dashboard-spfx
yo @microsoft/sharepoint
```

Choose **WebPart**, **No JavaScript framework**, and name it `MbseDashboard`. Accept the defaults for the rest of the scaffold, and retain the generated build files, dependencies, and configuration. Copy the two included files to the matching generated `src/webparts/mbseDashboard/` directory, replacing the generated web part and manifest. Ensure the scaffold's web part directory and import path match the generated project.

Then build and package:

```bash
npm install
npx heft build --production
npx heft package-solution --production
```

The `.sppkg` is produced in the generated project's `sharepoint/solution/` folder. Upload it to the SharePoint tenant App Catalog, approve deployment, install the app on the target site if required, and add **MBSE Dashboard** to a modern page. Publish the page. Consult the SPFx deployment guide for tenant-specific steps.

## Generate SharePoint lists and import Excel

Use the Python commands from the first version:

```bash
python python/main.py plan --model examples/model.puml --config examples/conf.txt
python python/main.py generate --model examples/model.puml --config examples/conf.txt
python python/main.py import-data --model examples/model.puml --config examples/conf.txt
```

Configure the real site URL in `examples/conf.txt`, Microsoft Entra ID application credentials via environment variables, and appropriate Graph permissions. Test in a non-production site.

## Supported dashboard configuration

```ini
[Dashboard.GFI.Organization]
type = Pie
field = gfi_organization_owner
title = GFI Distribution by Organization

[Dashboard.GFI.Received]
type = Time
field = gfi_received_date
aggregation = month
```

The exporter recognizes `Pie`, `Time`, `Bar`, `Column`, `KPI`, and `Table`. Time supports `day`, `week`, `month`, `quarter`, `year`. The implementation renders pie SVGs, bar-like distributions, count tables, and KPI totals. It does not implement stacked bars, chart axes, filters, or automatic page creation.

For class-typed lookup attributes, the web part loads the referenced list and maps SharePoint lookup IDs to its name field. This requires the corresponding lookup column to have been created with the expected internal name and the target list to be readable.

## Important limitations

- Python code is a **reference implementation**, not a production-ready schema synchronizer. It supports only a restricted PlantUML subset; association-only links are not transformed into lookups unless represented as class-typed attributes.
- Python document upload has only partial support; metadata for class-typed lookup fields and files larger than 4 MiB are not implemented.
- Dashboard configuration JSON must currently be uploaded to SharePoint manually. The SPFx web part itself must be built and deployed through the Microsoft-supported toolchain; this archive does not include a prebuilt `.sppkg`.
- SharePoint REST pagination is handled, but large-list thresholds, indexing, internal-name differences, and tenant-specific column behavior require integration testing.
- Live SharePoint/tenant integration and SPFx compilation were not executed in this environment. No deployment success is claimed.
- Charts load at render time; no timer-based refresh is included. Reload the page to refresh.
- The UI currently renders bar and time charts as proportional bars plus tables; it is a working reference UI rather than a full charting library.

## Official references

- [SPFx Heft toolchain](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/toolchain/sharepoint-framework-toolchain-rushstack-heft)
- [Connect SPFx to SharePoint REST](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/connect-to-sharepoint)
- [Deploy SPFx web part to a SharePoint page](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/serve-your-web-part-in-a-sharepoint-page)
