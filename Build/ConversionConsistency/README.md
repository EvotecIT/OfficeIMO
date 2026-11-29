# Conversion consistency checks

This tool compares the native PDF and image exports of authored documents. It checks every expected page, required text, physical dimensions, diagnostics, selected text positions and color regions. PNG, SVG, JPEG, TIFF and WebP are included. Poppler renders saved PDFs independently; Chromium renders SVG before its pixels are compared with the direct PNG export.

Each of those five image formats is required for every expected page. Capture,
bundle export and verification share an explicit format set, so adding an image
export enum value does not change this comparison contract. Other formats are
outside the suite's full-page pixel and geometry checks: PBM is monochrome and
ICO has icon-size limits. Their codec tests cover those separate contracts.

Suites supply a regular font through `fontPath` and may supply `boldFontPath`
for authored bold text. The report suite supplies both faces. The bundle records
both font hashes; font substitution remains a failing diagnostic.

SVG verification requests unhinted Chromium font rendering and records that
setting in the result. This keeps host-specific glyph grid fitting separate from
the comparison of supplied outlines; content, geometry and pixel tolerances
remain unchanged.

Searchable PDF baselines are checked against the authored coordinates. For SVG
glyph outlines, the shared SVG reader resolves each labelled carrier's paths,
ancestry and viewport into finite painted geometry. Its ink dimensions must match
the saved PDF's visible glyph boxes; their offset from the PDF baseline locates
the SVG baseline without mistaking a side bearing or ascender for the text origin.
The authored position tolerance is unchanged. Selectable SVG text is checked in
Chromium's PDF as before. An outlined position without a matching PDF glyph oracle
fails explicitly. These horizontal text-position checks do not replace the
independent raster, region or full-page comparisons.
Outline position proof accepts rectangular clips only when they contain every
contour point. Intersecting or other clips, soft masks and non-normal blending
fail explicitly because their visible ink is not proven by unmodified path bounds.

The source corpus covers HTML, PDF, DOCX, XLSX, PPTX, ODT, ODS, ODP, OneNote, email and EPUB documents, and Visio diagrams. PowerPoint cases include scaled, nested, rotated, and mirrored text groups. A separate report suite checks a two-page action register with 40 distinct action IDs, typed numeric cells, an inline chart, and subscript/superscript text.

## Run locally

Use .NET 8 or later, PowerShell 7, Poppler's `pdftoppm` on `PATH`, and the Chromium build installed through HtmlTinkerX. Run from the repository root:

```powershell
dotnet build Build/ConversionConsistency/OfficeIMO.ConversionConsistency.Tool.csproj -c Release -f net8.0

$tool = 'Build/ConversionConsistency/bin/Release/net8.0/OfficeIMO.ConversionConsistency.Tool.dll'
$evidence = '.artifacts/conversion-consistency'

dotnet $tool install-browser
dotnet $tool prepare --output "$evidence/fixtures"
dotnet $tool svg-content-safety --output "$evidence/svg-content-safety" --pdftoppm pdftoppm
dotnet $tool run --suite "$evidence/fixtures/suite.json" --output "$evidence/native"
dotnet $tool run --suite Build/ConversionConsistency/suite.json --output "$evidence/reports"
./Build/ConversionConsistency/Test-BundleContract.ps1 -BundlePath "$evidence/native" -PositionBundlePath "$evidence/reports" -OutputPath "$evidence/negative"
```

Linux needs Chromium's native operating-system dependencies. The Ubuntu 24.04 CI
image supplies them. On other Linux hosts, set `HTMLTINKERX_PLAYWRIGHT_WITH_DEPS=1`
before `install-browser` to request dependency installation. The workflow caches
the HtmlTinkerX browser installation and installs Poppler only when it is absent.

Output directories must be empty when preparing, exporting, or producing SVG content-safety evidence. Choose a new directory for another run, or remove only the earlier output that you own. `--case native-pptx` selects a single source case. `--repository` selects the repository root; `--pdftoppm` selects the independent rasterizer executable for verification. `--browser-executable` lets the SVG evidence command use an explicitly selected Chromium-family executable; CI uses the pinned Playwright browser. Unknown, duplicate, and inapplicable options are rejected.

`export` creates a bundle without checking it. `verify --output <bundle-directory>` verifies an existing bundle without rerunning conversion. Exit code `0` means the selected checks passed, `1` means verification failed, and `2` means an invocation or setup error prevented completion. Missing or modified page artifacts produce a failed case in `consistency-result.json`.

`svg-content-safety` inspects the tracked adversarial SVG, removes only cleanup-capable findings, reopens and reinspects the result, and renders both original and cleaned SVGs independently in Chromium under the offline network policy. Their browser PDFs are rasterized with Poppler and must be pixel-identical. The retained evidence records browser, source, cleaned-output, and raster hashes, cleanup counts, blocked external requests, exact pixel totals, and the diff image.

## Read the evidence

Each conversion case contains its PDF, all image pages, the independent PDF/SVG rasterizations, and pixel-difference images. `bundle.json` records source and output hashes, the source commit and tracked diff hash, untracked source-file hashes, font hash, rendering profile, native route, expected pages, and declared limitations. The SVG content-safety lane writes its browser PDFs, exact before/after PNGs, diff PNG, and `svg-content-safety-browser-evidence.json`. Task output under `.artifacts` is excluded from source provenance. `consistency-result.json` records conversion comparisons and failures, plus the external renderer versions.

Expected labels and geometry come from the authored source contract. Adding a case requires specifying the pages and content that should survive conversion. This prevents an empty image or a shared pagination mistake from passing simply because two export routes agree.

The default pixel allowance is 2% with a mean channel error of 3. The dense report fixtures allow 3%; tight worksheet crops allow 4% and a mean error of 4.5. Those cases also assert text positions separately, because small-font rasterization differs between the managed renderer and Chromium. Changing a tolerance requires inspecting the output and retaining independent content and geometry checks.

## Coverage limits

| Source | PDF coverage |
| --- | --- |
| HTML, PDF, DOCX, ODT, PPTX, ODP | Searchable text, page geometry, and pixels compared with native images |
| XLSX, ODS | Searchable text and paper-page dimensions; worksheet images use tighter content bounds |
| OneNote | Raster PDF pages compared with native images; no searchable PDF text layer |
| Visio | Searchable semantic PDF projection on paper pages; diagram images use the native diagram canvas |
| Email | External browser PDF checks body text and dimensions; native images include email presentation chrome |
| EPUB | External browser PDF from the authored chapter HTML, compared with native EPUB images |

These limits are stored per case. Reduced PDF coverage requires an explicit explanation. A passing result means the declared checks passed; it does not establish complete format fidelity or interchangeable Word, Excel, and HTML layouts.

The GitHub Actions job summary lists the case and page counts for passing comparisons. Failed checks retain the full `conversion-consistency` artifact for one day when GitHub accepts the upload. To download full evidence for a passing check, run the **Conversion consistency** workflow manually for the ref you want to inspect and select **Retain the full comparison bundle even when all checks pass**. That artifact is also retained for one day.

The negative checks verify that missing labels, missing or altered image files, a missing whole image format, duplicate pages, and invalid CLI options cannot produce a successful result. With `-PositionBundlePath`, they also move an actual labelled outline, remove, clip or mask its ink while retaining its label, and move a selectable SVG text baseline. Each artifact is rehashed and must fail the corresponding geometry check.
