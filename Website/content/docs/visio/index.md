---
title: "Create, Edit, and Export Visio Diagrams"
description: "OfficeIMO.Visio creates, edits, validates and exports VSDX diagrams in .NET without Microsoft Visio, with builders for common diagram types."
meta.seo_title: "Create, edit, and export VSDX Visio diagrams in .NET"
order: 52
packages:
  - OfficeIMO.Visio
cmdlets:
  - New-OfficeVisio
  - Add-OfficeVisioShape
  - Add-OfficeVisioConnector
commands:
  - officeimo convert
search_terms:
  - vsdx
  - visio diagram
  - create visio file
  - visio without visio
verified: 2026-11-14
---

`OfficeIMO.Visio` creates, edits, validates, and exports `.vsdx` diagrams without COM automation or Microsoft Visio. Use a diagram builder when your data already describes a topology or process, or work directly with pages, shapes, connectors, layers, Shape Data, and containers.

| You want to | Page |
|---|---|
| Generate flowcharts, architecture, network, org chart, sequence, timeline, or graph diagrams | [Generate Visio Diagrams with Builders](/docs/visio/diagram-builders/) |
| Load a VSDX, update shapes, edit Shape Data and layers, or validate output | [Edit and Validate Visio Diagrams](/docs/visio/editing-and-validation/) |
| Place shapes from built-in catalogs or VSSX/VSTX stencil packs | [Use Visio Stencils and Shape Catalogs](/docs/visio/stencils-and-catalogs/) |
| Export SVG, PNG, JPEG, TIFF, WebP, or PDF | [Export Visio Diagrams to Images and PDF](/docs/visio/image-export/) |

## Create a diagram

### C#

<figure class="imo-docs-result"><a href="/images/docs/visio-create.webp" data-pf-media><img src="/images/docs/visio-create.webp" alt="Two connected boxes named Web and API" width="516" height="151" loading="lazy" decoding="async" /></a><figcaption>The connector stays glued when the shapes move.</figcaption></figure>

<!-- docs-picture: visio-create service-map.vsdx -->
```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;

using VisioDocument document = VisioDocument.Create("service-map.vsdx");
VisioPage page = document.AddPage("Services", OfficeLength.Inches(11), OfficeLength.Inches(8.5));

VisioShape web = page.AddRectangle(OfficeLength.Inches(2), OfficeLength.Inches(4), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "Web");
VisioShape api = page.AddRectangle(OfficeLength.Inches(5), OfficeLength.Inches(4), OfficeLength.Inches(1.6), OfficeLength.Inches(0.8), "API");

foreach (VisioShape box in new[] { web, api }) {
    box.FillColor = OfficeColor.Parse("3E63DD");
    box.StrokeColor = OfficeColor.Parse("3E63DD");
    box.TextStyle = new VisioTextStyle { Color = OfficeColor.White, Bold = true };
}

VisioConnector call = page.AddConnector(web, api, new VisioConnectorOptions {
    Kind = OfficeConnectorKind.Elbow, StartSide = VisioSide.Right, EndSide = VisioSide.Left
});
call.EndArrow = OfficeLineMarkerKind.Triangle;
call.Label = "calls";

document.Save();
```

### PowerShell

```powershell
New-OfficeVisio -Path .\service-map.vsdx -Title 'Service map' {
    Add-OfficeVisioShape -Key web -Text 'Web' -Left 1in -Top 2in
    Add-OfficeVisioShape -Key api -Text 'API' -Left 4in -Top 2in
    Add-OfficeVisioConnector -From web -To api -Kind Elbow -EndArrow Triangle -Label 'calls'
}
```

### CLI

Render the diagram to SVG or PDF:

```sh
officeimo convert service-map.vsdx service-map.svg
officeimo convert service-map.vsdx service-map.pdf
```
