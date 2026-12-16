# OfficeIMO.Visio.ChartForgeX

`OfficeIMO.Visio.ChartForgeX` projects ChartForgeX topology, flow and sequence diagrams into native, editable OfficeIMO.Visio pages. It depends on `OfficeIMO.ChartForgeX` for the conversion, `OfficeIMO.Core` and `OfficeIMO.Visio` only. See [OfficeIMO.ChartForgeX](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.ChartForgeX/README.md) for conversion options, SVG policy, fidelity reports and the packages for other formats.

For source builds, reference the project from the consuming project and make the ChartForgeX source projects available through the repository's project-reference configuration.

## Install

```sh
dotnet add package OfficeIMO.Visio.ChartForgeX
```

## Convert to editable Visio

Custom node surfaces become editable Visio geometry sections. Lines and cubic curves use coordinates relative to the shape so the outline scales with it. A Visio shape shares one fill and stroke across its sections. The conversion reports `nodeSurfacePaint` for differences such as mixed colors, partial opacity or dashes.

For draw.io diagrams, use the prepared topology with `LayoutMode = OfficeVisioVisualLayoutMode.Preserve` to keep resolved routes. When the importer emits branch anchors and separate captions, Visio keeps the anchors invisible and the text editable. The importer can supply `drawio.align` and `drawio.verticalAlign` on node extensions to place the editable text inside its shape. Topology connectors retain authored line widths at the configured pixels per inch and opaque label colors, including those from Mermaid. Moving a parent connector in Visio does not reposition these independent shapes.

For Mermaid flowcharts and swimlanes, the renderer can supply `mermaid.captionAlignment` on rectangular, rounded and text nodes. The editable Visio bridge uses this extension when the draw.io alignment is absent. A renderer that does not supply the extension retains the ordinary Visio alignment.

Topology shape and connector captions use the first authored font family, logical pixel size converted to points using `Dpi`, bold for weights of 600 and above, italics, and opaque text colors. Single and double underline and strikethrough are preserved. Other line patterns use a single line and produce a diagnostic. Font settings apply to the whole caption. Prepared connector label bounds take precedence over automatic text measurement.

Topology, flow, and sequence artifacts can be projected into native OfficeIMO.Visio diagrams.

| ChartForgeX family | Native shapes | Native connectors | Shape Data | Layout | Typical loss diagnostics |
| --- | --- | --- | --- | --- | --- |
| Topology (`TopologyChart`) | Nodes and groups as containers | Edges, glued to both ends, with prepared routes and labels where available | `CFX.Kind`, `CFX.TopologyNodeKind`, `CFX.Status`, `CFX.Role`, `CFX.Icon`, metrics, details, ports, extensions; hyperlinks from `Href` | `Auto` preserves complete prepared bounds and reflows incomplete layouts. `Preserve` requires prepared bounds. | `ArtworkNotProjected` (icons, symbols, badges), `EdgePresentationNormalized`, `AccessibilityNotProjected` |
| Flow (`FlowArtifact`) | Steps, lanes as containers | Connectors between steps | `CFX.FlowStepKind`, `CFX.FlowConnectorKind`, `CFX.Status`, `CFX.Role`, extensions | Native Visio layout | `LayoutRecomputed`, `NodeKindNormalized` (step kinds without a matching stencil), `ArtworkNotProjected` |
| Sequence (`SequenceArtifact`) | Participants, lifelines, activations, notes, fragments | Messages | `CFX.Id`, `CFX.SequenceParticipantKind`, `CFX.SequenceParticipantOrder`, `CFX.SequenceMessageKind`, fragment and activation fields | Native Visio layout | `LayoutRecomputed`, `EndpointLabelsNotRendered`, `ActivationNotProjected` |
| Charts, tables, KPI cards, canvases, stories | Not projected | Not projected | Not projected | | `ToVisio` throws `NotSupportedException`; place the SVG or PNG picture in Word, Excel, PowerPoint or PDF instead |

OfficeIMO.Visio has no public picture-insertion API yet, so non-semantic families have no in-Visio picture fallback. Nodes, containers, connectors, Shape Data, hyperlinks, sequence messages, activations, notes, and fragments remain editable after saving to VSDX. The conversion result includes the document, generated page, validated CFX interchange envelope, and a fidelity report.

```csharp
using ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio.ChartForgeX;

VisualArtifact artifact = topology.Prepare().ToArtifact("service-topology");
OfficeVisioVisualConversionResult visio = artifact.ToVisio(
    new OfficeVisioVisualOptions { PageName = "Service topology" });

visio.Document.Save("service-topology.vsdx");

if (visio.Report.HasLoss) {
    foreach (OfficeIMO.OfficeDiagnostic diagnostic in visio.Report.Diagnostics) {
        Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
    }
}
```

`AllProjectedObjectsEditable` reports whether the native objects can be edited independently. `HasLoss` is a separate fidelity decision: it becomes true only for warning diagnostics, when Visio cannot represent a source feature exactly, even though every projected shape remains editable. Disabling Shape Data or native hyperlinks is therefore reported when source semantics would otherwise be omitted. Information diagnostics describe lossless normalizations such as collision-safe Shape Data aliases. `ArtifactKind` preserves how the visual was authored, while `SemanticFamily` identifies the reusable topology, flow, or sequence projection. Use stable diagnostic codes (`OfficeDiagnosticCodes` constants such as `OfficeDiagnosticCodes.LayoutRecomputed`) and severity for automation, `Location` (`Kind:id/feature`, for example `Edge:e1/route`) to find the source entity, and `Message` for logs or user interfaces.

Pass a typed `VisualArtifactInterchangeEnvelope` directly when the caller shares the same ChartForgeX assembly identity. The adapter validates that object without serializing it first. Use `artifact.ToInterchangeUtf8Json()` and `jsonBytes.ToVisio()` across process or PowerShell assembly-load-context boundaries. Static SVG remains a separate fallback; the adapter does not infer editable semantics by scraping rendered markup. Unsupported artifact families fail closed for native Visio conversion. Complete topology envelopes preserve node and group bounds by default. Coordinates use `Dpi` to convert CFX pixels to Visio inches. Unpositioned topology, flow, and sequence inputs use native layout; `UseNaturalPageSize` keeps the CFX viewport as their minimum page size.

ChartForgeX owns chart and diagram semantics, deterministic rendering, interchange, watermarks, layout, and raster metadata. OfficeIMO owns document placement, native Visio projection, page layout, document/page watermarks, PDF composition, and Office package behavior.

## Preserve placement and enforce fidelity

`LayoutMode = Auto` preserves complete topology bounds and reflows other inputs. Choose `Preserve` to require prepared topology coordinates, or `Reflow` to explicitly request native layout. Prepared topology graphs retain their resolved connector routes and label rectangles. Envelopes without a resolved route retain authored connector bends and named port offsets; native route construction is reported when neither is available. Native titles use clear space above the preserved content; when no header band is available, the title is omitted and `TitleNotProjected` is reported. Native graph styling maps the source page background, card, surface, border, and foreground colors, with Arial text for portable previews. The page fill is a protected native adornment behind the editable graph objects; it keeps the same page count and gives titles and connector captions the intended light or dark surface. Set `NativeTheme` to override it, for example with `VisioStyleTheme.Technical()` for the previous native defaults. Curves, advanced edge styling, icons, source fonts, and complete CFX themes still have limits described by the diagnostics.

Native topology nodes preserve authored rectangle, ellipse, and diamond contours, and circles with square bounds. Rounded corners and other authored contours use native fallback geometry and report `NodeShapeNormalized` in the fidelity report.

Set `UseNativeShapeGroups = true` to preserve prepared topology membership as native, editable groups, including nested groups. Keep `IncludeGroups` enabled and use preserved layout. Group members retain their page positions, while connectors remain on the page and glued to their endpoints. Incomplete or unsupported group membership is reported as `GroupNotProjected`. The default projection uses background zones.

Authored swimlane headers use the ordinary editable Visio group caption. `PresentationNotProjected` identifies the group whose colored band, divider, or caption rotation remains in the interchange envelope.

Flow and sequence remain native editable diagrams with recomputed layout. Their prepared coordinates remain in the interchange envelope, and `LayoutRecomputed` reports that the native page uses a different layout. `Preserve` rejects those families instead of claiming exact placement.

```csharp
var options = new OfficeVisioVisualOptions {
    LayoutMode = OfficeVisioVisualLayoutMode.Preserve,
    Dpi = 96,
    LossPolicy = OfficeLossPolicy.Fail
};
var result = envelope.ToVisio(options);
result.Document.Save("topology.vsdx");
```

Set `LossPolicy = OfficeLossPolicy.Fail` to reject any reported loss. A rejected conversion throws `OfficeConversionException`; its `Report` explains the losses. To accept some losses and reject others, keep the default policy and inspect `Report.Diagnostics` by code. Conversion does not save a file.

## Export a report as one document

Pass an ordered sequence of envelopes to `ToVisioBook`. Each input becomes one page; repeated titles receive distinct page names. Each result in `Pages` exposes that page's fidelity report and shares the returned document.

```csharp
var book = envelopes.ToVisioBook(new OfficeVisioVisualBookOptions { PageOptions = options });
book.Document.Save("topology-report.vsdx");
```

ChartForgeX report pages can supply these envelopes through `report.Pages.Select(page => page.ToInterchangeEnvelope())`. Project `CrossPageLinks` into native page links to make every relationship navigable in Visio:

```csharp
var envelopes = report.Pages.Select(page => page.ToInterchangeEnvelope());
var links = report.CrossPageLinks.Select(link => new OfficeVisioVisualBookLink(
    link.SourcePage, link.SourceNodeId,
    link.TargetPage, link.TargetNodeId,
    link.EdgeId));

var book = envelopes.ToVisioBook(new OfficeVisioVisualBookOptions {
    Links = links.ToList(),
    MaxNavigationLinksPerEntity = 12,
    IncludeReturnLinks = true
});
book.Document.Save("topology-report.vsdx");
```

Duplicate targets are coalesced while their relationship identifiers remain in Shape Data. `OmittedNavigationCount` and `CFX.BookLink.Omitted` disclose links removed by the per-entity bound. ChartForgeX retains an original node identifier in `chartforgex.sourceId` whenever interchange projection has to shorten or disambiguate it, so report links still resolve against the editable Visio shape.
