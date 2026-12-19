# OfficeIMO.Pdf.ChartForgeX

`OfficeIMO.Pdf.ChartForgeX` adds ChartForgeX charts, diagrams and other visual artifacts to PDF flow content as drawings with vector paths and PDF text where supported. It depends on `OfficeIMO.ChartForgeX` for the conversion, `OfficeIMO.Core` and `OfficeIMO.Pdf` only. See [OfficeIMO.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX/README.md) for conversion options, SVG policy, fidelity reports and the packages for other formats.

For source builds, reference the project from the consuming project and make the ChartForgeX source projects available through the repository's project-reference configuration.

## Install

```sh
dotnet add package OfficeIMO.Pdf.ChartForgeX
```

## Add a visual to a PDF

```csharp
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.ChartForgeX;

content.VisualArtifact(artifact, spacingAfter: OfficeLength.Points(12));
document.AddVisualArtifact(artifact);
```

PDF constrains oversized drawings to their actual flow width, including padded containers and columns, without enlarging smaller visuals. Supply a `PdfDrawingStyle` to explicitly choose placement behavior; set `ConstrainToContentWidth = true` to retain automatic fitting with custom styling.

The visual is embedded as a PNG when SVG import is incomplete, or when the drawing uses a non-normal blend mode or a soft mask. This placement step happens after the conversion report is created. Set `LossPolicy = OfficeLossPolicy.Fail` on the conversion options to reject either fallback with an `OfficeConversionException`.
