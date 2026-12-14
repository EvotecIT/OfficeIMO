# OfficeIMO.PowerPoint.ChartForgeX

`OfficeIMO.PowerPoint.ChartForgeX` places ChartForgeX charts, diagrams and other visual artifacts on PowerPoint slides as SVG pictures with a PNG fallback. It depends on `OfficeIMO.ChartForgeX` for the conversion, `OfficeIMO.Core` and `OfficeIMO.PowerPoint` only. See [OfficeIMO.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX/README.md) for conversion options, SVG policy, fidelity reports and the packages for other formats.

For source builds, reference the project from the consuming project and make the ChartForgeX source projects available through the repository's project-reference configuration.

## Install

```sh
dotnet add package OfficeIMO.PowerPoint.ChartForgeX
```

## Place a visual on a slide

Fit a visual to a layout box: it keeps its proportions and is centered in the box. Or place it at a position at its own size.

```csharp
using OfficeIMO;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.ChartForgeX;

slide.AddVisualArtifact(artifact, presentation.SlideSize.GetContentBox(OfficeLength.Points(36)));
slide.AddVisualArtifact(artifact, OfficeLength.Points(36), OfficeLength.Points(72));
```

Reuse a conversion without rendering it again with `slide.AddVisualArtifact(visual, box)` or `slide.AddVisualArtifact(visual.WithSize(OfficeLength.Points(300)), OfficeLength.Points(36), OfficeLength.Points(72))`. A non-decorative picture uses the artifact title, or its ID when the title is empty, and keeps its accessible description.
