using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Reader.Excel;

internal static class ExcelImageAssets {
    private const string Svg = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

    internal static ReaderImageAssets Collect(ExcelDocument document, string sourceName,
        ReaderOptions options, string? sheetNameFilter, string? a1Range, IReadOnlyList<ReaderChunk> chunks, CancellationToken cancellationToken) {
        ILookup<string?, (int Top, ReaderChunk Chunk)>? rows = null;
        cancellationToken.ThrowIfCancellationRequested();
        var images = new ReaderImageAssets(sourceName, ReaderInputKind.Excel, options);
        ExcelPartRef workbook = ExcelPartRef.Workbook(document);
        OfficeXmlNode root = workbook.Root;
        int sheetNumber = 0;
        var range = ParseRange(a1Range);
        string? selectedSheet = string.IsNullOrWhiteSpace(sheetNameFilter) ? null : sheetNameFilter!.Trim();
        OfficeXmlNode sheets = ExcelDrawingMarkup.Child(root, root.NamespaceId, "sheets");
        foreach (OfficeXmlNode sheet in ExcelDrawingMarkup.Children(sheets).Where(sheet => sheet.Is(root.NamespaceId, "sheet"))) {
            cancellationToken.ThrowIfCancellationRequested();
            sheetNumber++;
            string? sheetName = sheet.Attribute("name");
            if (selectedSheet != null && !string.Equals(sheetName, selectedSheet, StringComparison.OrdinalIgnoreCase)) continue;
            ExcelPartRef worksheet = workbook.GetPartById(sheet.Attribute(R, "id"));
            if (worksheet.Kind != ExcelPartKind.Worksheet) continue;
            ExcelPartRef drawing = worksheet.Drawings;
            var placements = ReadWorksheetPlacements(drawing, cancellationToken);
            var visited = new HashSet<ExcelPartRef>();
            CollectParts(worksheet, drawing, placements, images, sheetNumber, sheetName, range, visited, PlaceInRows, cancellationToken);
        }
        return images;

        // A sheet with many rows has several chunks. The picture belongs to the last one that starts at or above it.
        void PlaceInRows(ReaderLocation picture, int row) {
            rows ??= chunks.Where(static chunk => chunk.Location.BlockIndex != null)
                .Select(static chunk => (Top: ParseRange(chunk.Location.A1Range)?.Item1 ?? 1, Chunk: chunk))
                .ToLookup(static item => item.Chunk.Location.Sheet, StringComparer.Ordinal);
            ReaderChunk? owner = null;
            foreach ((int top, ReaderChunk chunk) in rows[picture.Sheet]) {
                if (owner == null || top <= row) owner = chunk;
            }
            if (owner == null) return;
            ReaderPicturePlace.SetChunk(picture, owner);
            picture.SourceBlockIndex = owner.Location.SourceBlockIndex;
        }
    }

    private static void CollectParts(ExcelPartRef container, ExcelPartRef drawing, Dictionary<string, List<Placement>> placements,
        ReaderImageAssets images, int sheetNumber, string? sheetName, (int Top, int Left, int Bottom, int Right)? range,
        HashSet<ExcelPartRef> visited, Action<ReaderLocation, int> placeInRows, CancellationToken cancellationToken) {
        if (!visited.Add(container)) return;
        // VML refers to its pictures without DrawingML, and Office reads VML that is not namespace-well-formed XML,
        // so its markup is not parsed for placements it cannot hold.
        OfficeXmlNode Markup() => container.Kind == ExcelPartKind.VmlDrawing ? default : container.Root;
        // One pass over the markup serves all pictures of the part.
        Dictionary<string, List<Placement>>? shown = null;
        HashSet<string>? ignored = null;
        foreach ((string id, ExcelPartRef part) in container.Parts) {
            cancellationToken.ThrowIfCancellationRequested();
            if (part.Kind == ExcelPartKind.Image) {
                List<Placement>? instances = null;
                if (container == drawing) placements.TryGetValue(id, out instances);
                if (instances == null) (shown ??= ReadDrawingPlacements(Markup(), cancellationToken)).TryGetValue(id, out instances);
                if (instances == null) {
                    // An image that only ignored markup refers to is neither a placement nor an image without one.
                    if ((ignored ??= ReadImageReferences(Markup(), cancellationToken)).Contains(id)) continue;
                    instances = new() { default };
                }
                images.TrimPlacements(instances);
                foreach (Placement placement in instances) {
                    if (range is { } bounds &&
                        (placement.Row == null || placement.Column == null ||
                         placement.Row < bounds.Top || placement.Row > bounds.Bottom ||
                         placement.Column < bounds.Left || placement.Column > bounds.Right)) continue;
                    OfficeDocumentAsset? asset = images.Add(part.Uri!, part.ContentType, id, part.OpenRead, placement.AltText, placement.Title, placement.Crop,
                        sheetNumber: sheetNumber, sheetName: sheetName);
                    if (asset?.Location != null && placement.Row is int row) placeInRows(asset.Location, row);
                }
            } else {
                CollectParts(part, drawing, placements, images, sheetNumber, sheetName, range, visited, placeInRows, cancellationToken);
            }
        }
    }

    private static Dictionary<string, List<Placement>> ReadWorksheetPlacements(ExcelPartRef drawing, CancellationToken cancellationToken) {
        var placements = new Dictionary<string, List<Placement>>(StringComparer.Ordinal);
        foreach (OfficeXmlNode picture in ExcelDrawingMarkup.Descendants(drawing.Root)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!picture.Is(Xdr, "pic")) continue;
            OfficeXmlNode fill = ExcelDrawingMarkup.Child(picture, Xdr, "blipFill");
            string? id = ExcelDrawingMarkup.Child(fill, A, "blip").Attribute(R, "embed");
            if (string.IsNullOrWhiteSpace(id)) continue;
            if (!placements.TryGetValue(id!, out List<Placement>? instances)) {
                if (drawing.GetPartById(id).Kind != ExcelPartKind.Image) continue;
                placements.Add(id!, instances = new());
            }
            OfficeXmlNode properties = ExcelDrawingMarkup.Child(ExcelDrawingMarkup.Child(picture, Xdr, "nvPicPr"), Xdr, "cNvPr");
            OfficeXmlNode anchor = picture.AncestorOrSelf(Xdr, "twoCellAnchor");
            if (anchor.IsNone) anchor = picture.AncestorOrSelf(Xdr, "oneCellAnchor");
            OfficeXmlNode from = ExcelDrawingMarkup.Child(anchor, Xdr, "from");
            instances.Add(new Placement(properties.Attribute("descr"), properties.Attribute("title"),
                ReadMarker(from, "row"), ReadMarker(from, "col"), ReadCrop(fill)));
        }
        return placements;
    }

    private static Dictionary<string, List<Placement>> ReadDrawingPlacements(OfficeXmlNode root, CancellationToken cancellationToken) {
        var placements = new Dictionary<string, List<Placement>>(StringComparer.Ordinal);
        foreach (OfficeXmlNode node in ExcelDrawingMarkup.Descendants(root)) {
            cancellationToken.ThrowIfCancellationRequested();
            var (first, second) = ImageReferences(node);
            if (first == null && second == null) continue;
            OfficeXmlNode picture = node.AncestorOrSelf(Pic, "pic");
            OfficeXmlNode properties = ExcelDrawingMarkup.Child(ExcelDrawingMarkup.Child(picture, Pic, "nvPicPr"), Pic, "cNvPr");
            var placement = new Placement(properties.Attribute("descr"), properties.Attribute("title"), null, null, ReadCrop(node.Parent));
            Add(first);
            if (second != first) Add(second);

            void Add(string? id) {
                if (id == null) return;
                if (!placements.TryGetValue(id, out List<Placement>? instances)) placements.Add(id, instances = new());
                instances.Add(placement);
            }
        }
        return placements;
    }

    /// <summary>Lists all image references, including those of ignored markup.</summary>
    private static HashSet<string> ReadImageReferences(OfficeXmlNode root, CancellationToken cancellationToken) {
        var references = new HashSet<string>(StringComparer.Ordinal);
        foreach (OfficeXmlNode node in ExcelDrawingMarkup.Descendants(root, includeIgnoredMarkup: true)) {
            cancellationToken.ThrowIfCancellationRequested();
            var (first, second) = ImageReferences(node);
            if (node.Is(Svg, "svgBlip")) first = node.Attribute(R, "embed");
            if (first != null) references.Add(first);
            if (second != null) references.Add(second);
        }
        return references;
    }

    private static (string? First, string? Second) ImageReferences(OfficeXmlNode node) =>
        node.Is(A, "blip") ? (node.Attribute(R, "embed"), node.Attribute(R, "link"))
        : ExcelDrawingMarkup.IsWorksheetPicture(node) ? (node.Attribute(R, "id"), null) : default;

    private static OfficeImageSourceCrop ReadCrop(OfficeXmlNode fill) {
        OfficeXmlNode crop = ExcelDrawingMarkup.Child(fill, A, "srcRect");
        return ReaderRecognitionImage.ReadCrop(crop.Attribute("l"), crop.Attribute("t"), crop.Attribute("r"), crop.Attribute("b"));
    }

    private static int? ReadMarker(OfficeXmlNode from, string name) =>
        ExcelDrawingMarkup.Child(from, Xdr, name).InnerText is string text &&
        int.TryParse(text, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int index) &&
        index >= 0 && index < int.MaxValue ? index + 1 : null;

    private static (int, int, int, int)? ParseRange(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        string range = value!.Substring(value.LastIndexOf('!') + 1);
        if (ExcelA1.TryParseRangeCoordinates(range, out int top, out int left, out int bottom, out int right))
            return (top, left, bottom, right);
        return ExcelA1.TryParseCellReferenceCoordinates(range, out int row, out int column)
            ? (row, column, row, column) : null;
    }

    private readonly record struct Placement(string? AltText, string? Title, int? Row, int? Column, OfficeImageSourceCrop Crop);
}
