# OfficeIMO.JavaScript.Assets

OfficeIMO.JavaScript.Assets embeds the portable scripts built by [OfficeIMO JavaScript](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md). It exposes exact script content and SHA-256-based filenames to .NET applications that generate offline reports. It does not execute JavaScript and has no runtime dependencies.

The TypeScript package owns XLSX/CSV/PDF behavior, public core/ZIP/XML/OPC layers, npm exports, generated declarations and browser qualification. This project consumes its committed build output directly; there is no second JavaScript source tree or copied bundle directory.

The XLSX assets support [live conditional formatting](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#live-excel-conditional-formatting), including threshold/formula highlights, color scales and gradient data bars. Rules use bounded workbook metadata and preserve existing number/date formats unless an override is supplied.

The XLSX assets also write [native editable Excel charts](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#native-editable-excel-charts): clustered columns/bars, lines and pies with cached values and one hidden source worksheet per chart. These use Excel's chart drawing and editing; PNG images retain an existing rendering, and PDF graphics use the portable drawing contract.

The [grouped report writers](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#grouped-analytical-reports) consume explicitly group-ordered rows through one shared aggregation source. XLSX provides editable subtotals and native outlines; PDF provides group sections and continued-page context. Hosts supply translated labels and display policies.

## Install

```sh
dotnet add package OfficeIMO.JavaScript.Assets
```

## Use embedded assets

```csharp
using OfficeIMO.JavaScript.Assets;

string script = JavaScriptAssets.Script.Content;
string immutableName = JavaScriptAssets.Script.HashedFileName;
```

Each `JavaScriptAsset` exposes `FileName`, `Content`, `ContentHash` and `HashedFileName`. The hash is the first 16 lowercase hex digits of SHA-256 over UTF-8 bytes without BOM. Write `Content` as UTF-8 without BOM when delivering that filename.

| Asset | Surface |
| --- | --- |
| `Script` | Combined classic script, global `OfficeIMO` with all seven public namespaces |
| `XlsxScript` | Classic XLSX plus core/ZIP/XML/OPC/XLSX namespaces |
| `CsvScript` | Classic CSV plus core/CSV namespaces |
| `PdfScript` | Classic PDF document writer plus core/PDF namespaces |
| `ExecutionScript` | Optional classic worker handoff; load beside the selected writer |
| `Module` | Combined standalone ES module |
| `XlsxModule` | Standalone XLSX ES module |
| `CsvModule` | Standalone CSV ES module |
| `TabularImportModule` | Standalone ES module for CSV and XLSX input |
| `PdfModule` | Standalone PDF ES module |
| `ExecutionModule` | Standalone worker handoff ES module |
| `DataTablesScript` | Optional classic DataTables/Buttons bridge with XLSX/CSV/PDF writers |
| `DataTablesModule` | Optional standalone DataTables bridge ES module |
| `CanopyXScript` | Optional classic CanopyX record capture adapter with XLSX/CSV/PDF writers |
| `CanopyXModule` | Optional standalone CanopyX capture adapter ES module |
| `DataTablesAdapterScript`, `CanopyXAdapterScript` | The grid bridges without document writers; load `Script` from the same build first |
| `DataTablesAdapterModule`, `CanopyXAdapterModule` | The grid bridge ES modules without document writers; they import the sibling `officeimo.mjs` |
| `ChartForgeXScript`, `ChartForgeXModule` | Optional ChartForgeX chart capture integration: typed XLSX series and vector PDF |
| `ChartForgeXAdapterScript`, `ChartForgeXAdapterModule` | The ChartForgeX bridge without document writers; load `Script` (or import `officeimo.mjs`) from the same build first |

Every asset's `Minified` property returns its minified variant (`officeimo.min.js`, `officeimo-canopyx-adapter.min.mjs`, ...). Minified and readable classic scripts of one build share modules on a page. Each `.mjs` asset is its own module graph, so ES module consumers pass values only between modules from one assembly: a minified adapter module imports `officeimo.min.mjs`, a readable one `officeimo.mjs`.

The standalone classic scripts compose in either order; an adapter script needs `Script` (or its minified variant) from the same build loaded first. Classic scripts work in a plain `file://` page or a host-owned worker. The `Workbook`, `writeCsv` and `saveBlob` root helpers remain available. Browser local-file policy can block ES module imports; serve modules through HTTP(S). The standalone `.mjs` assets contain their module graph and require no relative runtime imports; only the adapter modules import their sibling combined module.

The [offline current-view example](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript.Examples/README.md) produces an inline HTML report and an HTML/script bundle. Both export filtered, sorted, reordered and visible table data without a server. Full-dataset Excel generation at report-build time remains on OfficeIMO.Excel. Grid, iframe, CSP and download policy belong to the host integration.

The PDF assets provide paginated tables, repeated headings, totals, styled text runs and links, paragraph keep controls, bounded paragraph groups, images and vector paths, page decorations and native TrueType subsetting. Supply embedding-permitted font bytes for Unicode text; no fonts or font loader are embedded in the package. The [PDF contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#pdf-tables) owns supported text/layout profiles and resource limits, including [composed reports](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#compose-a-pdf-report). Tagged output provides the supported logical structure and link associations; assistive-technology acceptance and PDF/UA conformance remain separate qualification.

`PdfFont.create(bytes, { signal })` prepares an immutable font cooperatively; glyph subsetting also observes cancellation during finalization. Optional `maxImageWorkingBytes` bounds owned image snapshots, decoded planes and scanlines before allocation. It excludes caller input, completed output and native compression/inflation memory; the TypeScript owner documents its exact scope.

The execution assets expose `executeWorkerExport` on the page and `handleWorkerExports` in a host-created worker. They copy bounded projected row batches, reconstruct portable cells and Dates, and acknowledge output bytes before the next chunk. Progress, cancellation and failure use the same transport. The host owns worker construction, URL/CSP policy, source I/O, partial destination output and final termination. Configuration carries portable data rather than functions, live grids or font objects. See the [worker example and limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#workers-and-paged-sources).

The DataTables assets expose `registerDataTablesButtons`, `createDataTablesExport`, `exportDataTable` and `writeDataTableTo`. They use an already installed DataTables/Buttons host and do not embed DataTables, jQuery or a third-party document writer. Loading an asset does not register buttons automatically. The [JavaScript integration guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#datatables-excel-csv-and-pdf-exports) owns options and compatibility limits.

The CanopyX assets expose `createCanopyExport`, `exportCanopy` and `writeCanopyTo`. They consume an immutable native grid capture without embedding CanopyX or registering UI controls. The [CanopyX integration guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md#canopyx-record-exports) owns raw/display values, semantic tones, datetime preservation, streaming and presentation diagnostics.

## Build or install a local asset package

From the OfficeIMO repository root:

```sh
dotnet pack Sources/OfficeIMO.JavaScript.Assets/OfficeIMO.JavaScript.Assets.csproj -c Release -o /path/to/local-packages
dotnet add /path/to/report/Report.csproj package OfficeIMO.JavaScript.Assets --source /path/to/local-packages
```

The package targets .NET Standard 2.0, .NET 8, .NET 10 and .NET Framework 4.7.2 on Windows. Its build embeds `Sources/OfficeIMO.JavaScript/bundles/*.js` and `*.mjs`; Node is unnecessary for a .NET build or consuming application. Contributors changing TypeScript run `npm ci`, `npm run build` and `npm test` in `OfficeIMO.JavaScript` and commit the regenerated bundles.

The [JavaScript package guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.JavaScript/README.md) owns installation, examples, options and format limits. The [architecture guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.javascript-architecture.md) explains how npm and the asset adapter map to each other. [Browser verification](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/BrowserExports/README.md) tests exact embedded bytes/hashes, C# readers, Open XML validation and isolated npm/NuGet consumers.
