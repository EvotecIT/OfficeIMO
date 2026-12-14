# OfficeIMO.Word.ChartForgeX

`OfficeIMO.Word.ChartForgeX` places ChartForgeX charts, diagrams and other visual artifacts in Word documents as SVG pictures with a PNG fallback. It depends on `OfficeIMO.ChartForgeX` for the conversion, `OfficeIMO.Core` and `OfficeIMO.Word` only. See [OfficeIMO.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX/README.md) for conversion options, SVG policy, fidelity reports and the packages for other formats.

For source builds, reference the project from the consuming project and make the ChartForgeX source projects available through the repository's project-reference configuration.

## Install

```sh
dotnet add package OfficeIMO.Word.ChartForgeX
```

## Put a chart in Word

Prepare the chart at its intended document size, then insert its artifact. `OfficeVisualDocumentStyle` uses point-based typography and the shared light/dark palette. Word constrains an oversized visual to the paragraph's available content width when no explicit size is supplied.

```csharp
using ChartForgeX.Core;
using ChartForgeX.Primitives;
using ChartForgeX.Rendering;
using ChartForgeX.VisualArtifacts;
using OfficeIMO.ChartForgeX;
using OfficeIMO.Word;
using OfficeIMO.Word.ChartForgeX;

var chart = Chart.Create().AddLine("Revenue", new[] {
    new ChartPoint(1, 42), new ChartPoint(2, 58), new ChartPoint(3, 73)
});
var context = OfficeVisualDocumentStyle.Default.CreateContext(
    frame: new VisualFrame("Quarterly sales", showLegend: false));
var artifact = chart.Prepare(context).ToArtifact("sales-quarter");
artifact.Accessibility.TextAlternative("Quarterly sales", "Revenue: 42, 58 and 73.");

using var document = WordDocument.Create("sales.docx");
document.AddParagraph().AddVisualArtifact(artifact);
document.Save();
```

Word uses the containing cell or owning section, authored columns, margins and direct paragraph indents. `paragraph.GetContentWidth()` exposes that estimate for preparation. Unequal flowing columns use their smallest authored width. Shared headers with differing section widths and unsupported text boxes require explicit dimensions. This is authored geometry, not Microsoft Word's measured pagination or automatic table layout.

Set `WidthPoints` or `HeightPoints` for an explicit size. With both supplied, the default `Fit = OfficeImageFit.Contain` keeps the whole visual within the box without distortion. Choose `Stretch` explicitly for exact dimensions. Cropped `Cover` fitting is not supported by this bridge. Slide boxes and worksheet ranges supply their own final placement bounds.

Reuse a conversion with `paragraph.AddVisualArtifact(visual)`. A non-decorative picture uses the artifact title, or its ID when the title is empty, and keeps its accessible description.
