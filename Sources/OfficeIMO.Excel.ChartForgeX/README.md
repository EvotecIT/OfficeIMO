# OfficeIMO.Excel.ChartForgeX

`OfficeIMO.Excel.ChartForgeX` places ChartForgeX charts, diagrams and other visual artifacts on Excel worksheets as SVG pictures with a PNG fallback. It depends on `OfficeIMO.ChartForgeX` for the conversion, `OfficeIMO.Core` and `OfficeIMO.Excel` only. See [OfficeIMO.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX/README.md) for conversion options, SVG policy, fidelity reports and the packages for other formats.

For source builds, reference the project from the consuming project and make the ChartForgeX source projects available through the repository's project-reference configuration.

## Install

```sh
dotnet add package OfficeIMO.Excel.ChartForgeX
```

## Place a visual on a worksheet

Fit a visual to an authored range: it keeps its proportions and is centered in the range. Or anchor it to a cell at its own size.

```csharp
using OfficeIMO.Excel;
using OfficeIMO.Excel.ChartForgeX;

using var document = ExcelDocument.Create("sales.xlsx");
ExcelSheet sheet = document.AddSheet("Sales");
sheet.AddVisualArtifact("B4:I18", artifact);
sheet.AddVisualArtifact(20, 2, artifact);
document.Save();
```

Reuse a conversion without rendering it again with `sheet.AddVisualArtifact("B4:I18", visual)` or `sheet.AddVisualArtifact(row, column, visual)`. A non-decorative picture uses the artifact title, or its ID when the title is empty, and keeps its accessible description.
