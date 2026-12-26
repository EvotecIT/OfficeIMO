# Visio

Open work for Visio drawings, stencils and templates. The [Visio guide](../officeimo.visio-guide.md) describes current support, and the [Visio PDF package](../../Sources/OfficeIMO.Visio.Pdf/README.md) covers page export.

## Binary files

- **Older and more varied VSD files**: Extend [binary import](../officeimo.visio-guide.md#legacy-binary-visio) beyond version 11 to earlier generations, unsupported curves, foreign objects, fields and custom data, checked with drawings and stencils from other producers.
- **Writing binary Visio files**: Create, edit and save binary drawings through the shared model, with a report for every loss. Microsoft Visio must open, edit and save the result.

## Content preservation

- **V1 text and styles**: Cover more paragraph styles, bullet kinds, mixed formatting, font names and [inherited styles](../officeimo.visio-guide.md#cached-text-style-inheritance) in legacy XML files from other producers.
- **V1 layers and links**: Edit native layers, and confirm [layer and hyperlink](../officeimo.visio-guide.md#native-layers-and-hyperlinks) preservation for shapes with several links or links inherited from a master.
- **V1 nested content and custom data**: Preserve more nested groups, masters, formulas, row identities, palettes, named custom sections and foreign resources. The load policy stays explicit, and each operation reports what it loses.

## Diagram editing

- **V2 connectors**: Support more custom glue and routing, including dynamic rerouting and glue that depends on formulas, beyond [static connection points](../officeimo.visio-guide.md#connector-glue-at-connection-points).
- **V2 replacing masters**: Extend [master replacement](../officeimo.visio-guide.md#replace-an-existing-shape-or-group-master) to changes of the shape hierarchy, masters with several roots, and formula-dependent content.
- **V2 resizing**: Resize shapes with freely rotated child or text frames, and update formula-dependent values, beyond the [current resize rules](../officeimo.visio-guide.md#resize-an-existing-shape-or-group).
- **V2 text frames**: Support sheared [text frames](../officeimo.visio-guide.md#cached-shape-text-frame-placement), their source formulas and dynamic styles, and compare reflected frames with Visio.
- **V2 geometry and scale**: Check curves, [drawing scale](../officeimo.visio-guide.md#physical-drawing-scale), [geometry flags](../officeimo.visio-guide.md#native-geometry-flags), multi-path connectors, arrows and [reflected layouts](../officeimo.visio-guide.md#page-coordinates-and-reflected-diagrams) with files from other producers and in Visio.

## Rendering and export

- **Visio to PDF**: Improve masters, grouped shapes, layers, theme effects, data graphics, connector routing, embedded objects and page backgrounds, using Visio-produced files and page comparisons.
- **V3 page appearance**: Compare [diagram pages](../../Sources/OfficeIMO.Visio.Pdf/README.md#diagram-pages) with Visio for backgrounds of a different size or scale, connector fills, reflected frames, text fitting, arrows, mixed formatting and [selected layers](../officeimo.visio-guide.md#layer-selection-in-previews).
- **V3 opening in Visio**: Confirm that Microsoft Visio opens, edits and saves files from all three XML families. Schema checks and reopening files in OfficeIMO alone are not enough.
- **V3 output and extraction**: Check SVG, image and PDF output and Reader text against labelled content and Visio's own output.

## Speed and limits

- **Large drawings**: Reduce the memory needed to create, load and inspect large VSDX files, which was about 49 MiB to create a 3.35 MB file and 60 MiB to load it. Pages, shapes, connectors, Shape Data and unknown content must stay the same.
- **V3 resource limits**: Test resource limits with fixed inputs, and measure large files in optional runs.
