using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// Copies parts of one package into another together with every part they relate to, such as a chart with its embedded
/// workbook, colours and style. Each source part is copied once and keeps its relationship ids in the copy.
/// </summary>
internal sealed class WordPackagePartCopier {
    internal const int MaxDepth = 128;

    private readonly OfficeOpcEditablePackage _source;
    private readonly OfficeOpcEditablePackage _destination;
    private readonly Action<string, string?>? _copied;
    private readonly Dictionary<string, string> _copies = new(StringComparer.OrdinalIgnoreCase);

    /// <param name="source">The package the parts are read from.</param>
    /// <param name="destination">The package the copies are written to.</param>
    /// <param name="copied">Called with each copy's part name and content type.</param>
    internal WordPackagePartCopier(OfficeOpcEditablePackage source, OfficeOpcEditablePackage destination, Action<string, string?>? copied = null) {
        _source = source;
        _destination = destination;
        _copied = copied;
    }

    /// <summary>A relationship of a part: its id, type and target, and the part it points at when that part exists.</summary>
    internal readonly struct Link {
        internal Link(string id, string type, string target, bool external, string? part) {
            Id = id;
            Type = type;
            Target = target;
            External = external;
            Part = part;
        }

        internal string Id { get; }
        internal string Type { get; }
        internal string Target { get; }
        internal bool External { get; }
        internal string? Part { get; }
    }

    /// <summary>The relationships of <paramref name="partName"/> in <paramref name="package"/>.</summary>
    internal static List<Link> Links(OfficeOpcEditablePackage package, string partName) {
        var links = new List<Link>();
        string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(partName);
        if (!package.PartExists(relationshipsPart)) return links;
        OfficeXmlTree relationships = package.GetRelationships(partName);
        // Targets resolve from the entries read here: a lookup by id would read every relationship again for each link.
        string? sourceDirectory = OfficeOpcPartNames.GetRelationshipSourceDirectory(relationshipsPart);
        var targets = new Dictionary<string, string?>(StringComparer.Ordinal);
        foreach (OfficeXmlNode link in new OfficeXmlNode(relationships, relationships.Root)
                     .Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
            if (link.Attribute("Id") is not { } id) continue;
            bool external = string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
            // A repeated id resolves to the target of its first entry.
            if (!targets.TryGetValue(id, out string? part)) {
                part = external ? null : OfficeOpcPartNames.ResolveRelationshipTargetFrom(sourceDirectory, link.Attribute("Target"));
                targets.Add(id, part);
            }
            if (external) part = null;
            if (part != null && !package.PartExists(part)) part = null;
            links.Add(new Link(id, link.Attribute("Type") ?? string.Empty, link.Attribute("Target") ?? string.Empty, external,
                part == null ? null : package.GetPartName(part) ?? part));
        }
        return links;
    }

    private const string ChartExRelationshipType = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
    private const string DiagramPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "diagram";
    private const string DiagramDataRelationshipType = DiagramPrefix + "Data";

    /// <summary>
    /// Whether a copy of content that refers to a part through <paramref name="relationshipType"/> needs its own copy of
    /// the part: a chart's markup and embedded workbook change when one copy's data does, while a picture never changes.
    /// The same goes for a SmartArt diagram, an embedded object and a control.
    /// </summary>
    internal static bool IsCopiedWithContent(string relationshipType) =>
        relationshipType is OfficeOpcRelationshipTypes.Chart or ChartExRelationshipType or OfficeOpcRelationshipTypes.Package or
            OfficeOpcRelationshipTypes.OleObject or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "control" or
            DiagramDataRelationshipType or DiagramPrefix + "Layout" or DiagramPrefix + "QuickStyle" or DiagramPrefix + "Colors" or
            "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

    /// <summary>
    /// Copies the drawing that Office stores with a diagram. It belongs to the part that shows the diagram, and the diagram's
    /// data names its relationship there, so the copy <paramref name="dataCopy"/> has to name one of its own part.
    /// </summary>
    /// <param name="type">The type of the relationship that was copied. Only a diagram's data has a stored drawing.</param>
    /// <param name="dataCopy">The copied data part.</param>
    /// <param name="sourceOwner">The source part that shows the diagram.</param>
    /// <param name="owner">The destination part that shows the copy.</param>
    /// <param name="sourceLinks">The relationships of <paramref name="sourceOwner"/> when the caller has read them.</param>
    internal void CopyDiagramDrawing(string type, string dataCopy, string sourceOwner, string owner, IReadOnlyDictionary<string, Link>? sourceLinks = null) {
        if (type != DiagramDataRelationshipType) return;
        OfficeXmlTree data = _destination.GetXml(dataCopy);
        foreach (OfficeXmlNode extension in new OfficeXmlNode(data, data.Root).DescendantElements().Where(node => node.LocalName == "dataModelExt").ToList()) {
            if (extension.Attribute("relId") is not { Length: > 0 } id) continue;
            Link drawing = sourceLinks == null ? Links(_source, sourceOwner).FirstOrDefault(link => link.Id == id)
                : sourceLinks.TryGetValue(id, out Link known) ? known : default;
            if (drawing.Part is not { } part) continue;
            extension.SetAttribute("relId", _destination.AddRelationship(owner, drawing.Type, RelationshipTarget(owner, Copy(part)),
                id: OfficeOpcEditablePackage.RandomRelationshipId()));
        }
    }

    /// <summary>A target relative to the source part's folder when the part is under it, and the absolute part name otherwise.</summary>
    internal static string RelationshipTarget(string sourcePart, string part) {
        string folder = sourcePart.Substring(0, sourcePart.LastIndexOf('/') + 1);
        return part.StartsWith(folder, StringComparison.Ordinal) ? part.Substring(folder.Length) : part;
    }

    /// <summary>
    /// Checks that the parts <paramref name="sourcePart"/> depends on can be copied, without changing either package.
    /// </summary>
    internal void Validate(string sourcePart) {
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pending = new Stack<(string Part, int Depth)>();
        pending.Push((sourcePart, 0));
        while (pending.Count > 0) {
            (string part, int depth) = pending.Pop();
            if (!visited.Add(part)) continue;
            if (depth >= MaxDepth) throw DepthExceeded();
            List<Link> links = Links(_source, part);
            for (int index = links.Count - 1; index >= 0; index--) {
                if (links[index].Part is { } child) pending.Push((child, depth + 1));
            }
        }
    }

    /// <summary>Copies a source part and everything it relates to, or returns the copy made before.</summary>
    internal string Copy(string sourcePart) {
        if (_copies.TryGetValue(sourcePart, out string? existing)) return existing;
        Validate(sourcePart);
        return CopyPart(sourcePart, depth: 0);
    }

    private string CopyPart(string sourcePart, int depth) {
        if (depth >= MaxDepth) throw DepthExceeded();
        string target = FreePartName(_destination, sourcePart);
        _copies[sourcePart] = target;

        string? contentType = _source.GetContentType(sourcePart);
        string extension = Path.GetExtension(target).TrimStart('.');
        if (contentType != null && extension.Length != 0 && !IsXmlContentType(contentType) && _destination.GetContentType(target) == null) {
            _destination.AddDefaultContentType(extension, contentType);
        }
        _destination.CreateBinaryPart(target, contentType == null || _destination.GetContentType(target) == contentType ? null : contentType,
            _source.ReadPartBytes(sourcePart));
        if (_source.GetParsedXml(sourcePart) is { } sourceTree) {
            OfficeXmlTree copy = _destination.GetXml(target);
            WordPackageView.CopyGridNormalizationState(new OfficeXmlNode(sourceTree, sourceTree.Root), new OfficeXmlNode(copy, copy.Root));
        }
        _copied?.Invoke(target, contentType);

        foreach (Link link in Links(_source, sourcePart)) {
            if (link.Part is { } child) {
                string copied = _copies.TryGetValue(child, out string? mapped) ? mapped : CopyPart(child, depth + 1);
                _destination.AddRelationship(target, link.Type, RelationshipTarget(target, copied), id: link.Id);
            } else {
                _destination.AddRelationship(target, link.Type, link.Target, external: link.External, id: link.Id);
            }
        }
        return target;
    }

    private static InvalidDataException DepthExceeded() =>
        new($"Word package part dependencies exceed the supported limit of {MaxDepth} levels.");

    private static bool IsXmlContentType(string contentType) =>
        contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) || contentType.EndsWith("/xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>The part's name when the package doesn't have it, otherwise the name with the next free number.</summary>
    internal static string FreePartName(OfficeOpcEditablePackage package, string partName) {
        if (!package.PartExists(partName)) return partName;
        int slash = partName.LastIndexOf('/');
        int dot = partName.LastIndexOf('.');
        if (dot < slash) dot = partName.Length;
        string stem = partName.Substring(0, dot).TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
        if (stem.Length <= slash + 1) stem = partName.Substring(0, dot);
        return package.NumberedPartName(stem, partName.Substring(dot));
    }
}
