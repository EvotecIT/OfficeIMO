# Reporting qualification on Windows

Run these checks outside the normal solution on a Windows machine with a trusted ReportViewer installation. Keep private templates, key material, caches and exports outside the checkout. Use a fresh output directory for each run.

1. In Windows PowerShell 5.1, point `$assemblies` to the WinForms ReportViewer assemblies and Microsoft.SqlServer.Types.dll. The script starts from the pinned RegionalSales fixture and creates 28 scenarios. Five use a two-column ledger with detail rows, subtotals or sorting. The other 23 vary the original nested table, its expressions, page settings or input rows.

   ```powershell
   ./Build/Reporting/New-ReportViewerReference.ps1 -AssemblyDirectory $assemblies -OutputDirectory D:/Scratch/report-oracle -Suite
   ```

2. In PowerShell 7, build the local NuGet packages and run the external consumers. The optional native build requires the Windows x64 NativeAOT toolchain. The additional `-OrderSummary` check requires the authorized synthetic order template and a caller-supplied format key in the process environment. Keep it out of command history.

   ```powershell
   ./Build/Reporting/Test-ReportingPackages.ps1 -WorkPath D:/Scratch/report-packages -Native -ReferenceDirectory D:/Scratch/report-oracle
   ```

3. Install Python 3.10 or later and put Poppler's `pdfinfo` and `pdftotext` on PATH. The base comparison checks the original PDF and both XLSX profiles. The suite checks SHA-256 against the producer manifest, PDF page counts, dimensions on every page, per-page text, nonempty workbook values in sheet order, cell types and formula text. Inline and shared strings count as the same text type. The comparison reports populated cell counts by worksheet separately because the layout exporter creates one sheet per page. It reports maximum word position differences for matching pages. The script returns a nonzero exit code when a comparison fails, including the two known long-group cases. A text match alone does not establish visual equivalence.

   ```powershell
   $run = 'D:/Scratch/report-packages'
   python -B Build/Reporting/compare_outputs.py D:/Scratch/report-oracle "$run/net10" "$run/net472" "$run/win-x64"
   python -B Build/Reporting/compare_scenarios.py D:/Scratch/report-oracle "$run/scenarios/net10" "$run/scenarios/net472" "$run/scenarios/win-x64"
   ```

   Add `--appearance` to the second command to compare pages with Poppler's `pdftoppm` at 72 dpi. The denominator counts pixels where either page has a nonwhite pixel. A change exceeds 16 out of 255 in any RGB channel. The output includes the changed fraction and stderr line counts for each render. Inspect the renderer's font availability when diagnostics appear. These measurements help locate differences and do not affect the exit code. A dimension mismatch skips the pixel comparison and fails the suite.

4. With Word and Excel closed, run the native check in Windows PowerShell. Use only the synthetic output directory. It opens the files read-only, checks the heading and exports them to PDF. Inspect `office.json` and the exported pages for application-specific formatting, page breaks and missing content.

   ```powershell
   ./Build/Reporting/Test-OfficeReportOutputs.ps1 -InputDirectory D:/Scratch/report-packages/scenarios/net10 -OutputDirectory D:/Scratch/report-office
   ```

The [support matrix](../../Sources/OfficeIMO.Reporting/SUPPORT.md) describes the measured scope. Reopening generated files in Office cannot qualify a Crystal Designer resave.
