using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml {
    /// <summary>
    /// A part of the workbook package as engine code reads and edits it: its root element, its relationships, the parts
    /// it relates to and its bytes. Two handles of the same part are equal, so state kept per part can key on
    /// <see cref="Identity"/>.
    /// </summary>
    internal readonly partial struct ExcelPartRef : IEquatable<ExcelPartRef> {
        private readonly ExcelPackagePart? _part;
        private readonly ExcelSheet? _worksheet;
        // The content to read in place of the part's own, for a chart of another format.
        private readonly IOfficeChartPart? _chart;

        internal ExcelPartRef(ExcelPackagePart? part, ExcelSheet? worksheet = null) {
            _part = part is { Deleted: true } ? null : part;
            _worksheet = worksheet;
            _chart = null;
        }

        private ExcelPartRef(ExcelPackagePart? part, IOfficeChartPart chart) {
            _part = part;
            _worksheet = null;
            _chart = chart;
        }

        /// <summary>This part with the content of <paramref name="chart"/>, to be read as a classic chart part.</summary>
        internal ExcelPartRef WithChart(IOfficeChartPart chart) => new(_part, chart);

        internal static ExcelPartRef None => default;

        internal bool IsNone => _part == null;
        internal bool Exists => _part != null;

        /// <summary>The package part, or null.</summary>
        internal ExcelPackagePart? PackagePart => _part;

        internal ExcelPackage? Package => _part?.Package;

        internal object? Identity => _part;

        /// <summary>The state kept with the workbook part for its cell styles.</summary>
        internal ref object? StylesState => ref Required.StylesState;

        private ExcelPackagePart Required => _part ?? throw new InvalidOperationException("There is no part.");

        // ---- Parts of the workbook --------------------------------------------------------------------------------

        /// <summary>The worksheet part after pending cell and comment edits have been applied.</summary>
        internal static ExcelPartRef Worksheet(ExcelSheet sheet) => new(sheet.GetWorksheetPartForExternalAccess()._part, sheet);

        /// <summary>Gets the part for metadata and identity lookups. Cell readers and package writers use <see cref="Worksheet"/> to include pending edits.</summary>
        internal static ExcelPartRef WorksheetForMetadata(ExcelSheet sheet) => new(sheet.WorksheetMetadataPart._part, sheet);

        /// <summary>The workbook part.</summary>
        internal static ExcelPartRef Workbook(ExcelDocument document) => document.WorkbookPartRoot;

        /// <summary>The worksheet parts of the workbook, in relationship order.</summary>
        internal static IEnumerable<ExcelPartRef> WorksheetParts(ExcelDocument document) =>
            document.WorkbookPartRoot.PartsOfKind(ExcelPartKind.Worksheet);

        /// <summary>The chartsheet parts of the workbook.</summary>
        internal static IEnumerable<ExcelPartRef> ChartsheetParts(ExcelDocument document) =>
            document.WorkbookPartRoot.PartsOfKind(ExcelPartKind.Chartsheet);

        /// <summary>Whether the sheet's element is still in the workbook's sheet list.</summary>
        internal static bool IsSheetAttached(ExcelSheet sheet) => sheet.SheetEntryMarkup.Parent.Exists;

        /// <summary>The sheet id the workbook gives the sheet, or null.</summary>
        internal static uint? SheetId(ExcelSheet sheet) => sheet.SheetEntryMarkup.UInt32Attribute("sheetId");

        // ---- The part ---------------------------------------------------------------------------------------------

        /// <summary>The part name, such as <c>/xl/charts/chart1.xml</c>.</summary>
        internal string Name => _part?.Name ?? string.Empty;

        /// <summary>The URI of an existing part, which identifies it across relationships.</summary>
        internal Uri Uri => new(Required.Name, UriKind.Relative);

        internal string ContentType => _part == null ? string.Empty : _part.Package.ContentTypeOf(_part) ?? string.Empty;
        internal string? RelationshipType => _part?.RelationshipType;
        /// <summary>The relationship type with a strict namespace mapped to its transitional spelling.</summary>
        internal string? NormalizedRelationshipType =>
            _part?.RelationshipType is string type ? OfficeXmlNamespaces.NormalizeRelationshipType(type) : null;
        internal bool IsReadOnly => _part?.Package.IsReadOnly == true;
        internal bool ProcessesMarkupCompatibility => _part != null && _part.Package.CompatibilityTarget != null;

        /// <summary>
        /// The Office version whose markup-compatibility branches the package reads, or null when it keeps alternate
        /// content as written.
        /// </summary>
        internal OfficeOpenXmlFileFormatVersion? CompatibilityTarget => _part?.Package.CompatibilityTarget;

        internal bool HasExternalRelationships {
            get {
                if (_part == null) return false;
                foreach (ExcelRelationship relationship in _part.Package.Relationships(_part.Name)) {
                    if (relationship.IsExternal && !ExcelPackage.IsReferenceRelationship(relationship)) return true;
                }
                return false;
            }
        }

        internal bool IsRootLoaded => _part != null && _part.Package.ParsedTree(_part) != null;

        /// <summary>Whether the part still holds what the opened package stored; edits to its loaded tree do not count.</summary>
        internal bool IsStored => _part != null && _part.Package.IsStored(_part);

        /// <summary>Whether <paramref name="tree"/> is the part's current tree.</summary>
        internal bool HoldsTree(OfficeXmlTree tree) => _part != null && ReferenceEquals(_part.Package.ParsedTree(_part), tree);

        /// <summary>The part's bytes as the opened package stored them; null when that package did not store it.</summary>
        internal Stream? OpenStoredRead() => _part?.Package.OpenStoredRead(_part);

        internal ExcelPartKind Kind => _part == null ? ExcelPartKind.Other : _part.Package.KindOf(_part);

        /// <summary>The root element, read from the part on first use; none for a part without XML content.</summary>
        internal OfficeXmlNode Root {
            get {
                if (_part == null) return default;
                if (_chart != null) return _chart.ChartSpace;
                OfficeXmlTree? tree = _part.Package.Tree(_part);
                if (tree == null) return default;
                if (Kind == ExcelPartKind.Chart) OfficeOpenXmlChartTextReader.AttachChartPart(tree, new ExcelOwnedChartPart(this));
                return new OfficeXmlNode(tree, tree.Root);
            }
        }

        internal bool IsOwnedPivotPart => _part != null && ExcelPivotParts.IsOwnedPivotKind(Kind);

        internal PivotXml.Element? ReadLoadedPivotRootForSave() => IsOwnedPivotPart ? ExcelPivotParts.ReadLoadedPivotForSave(this) : null;

        /// <summary>Reads a pivot payload as a tree without keeping it as the part's root.</summary>
        internal OfficeXmlNode ReadPivotRoot() {
            if (_part == null || !IsOwnedPivotPart) return default;
            long maximum = _part.Package.MaxCharactersInPart;
            if (maximum > 0) {
                // The limit is checked while streaming, before the payload is buffered for parsing.
                var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = maximum };
                using Stream source = OpenRead();
                using var reader = XmlReader.Create(source, settings);
                while (reader.Read()) { }
            }
            byte[] bytes = ReadCurrentBytes();
            if (bytes.Length == 0) return default;
            Func<string, bool>? compatibility = ExcelPivotParts.CompatibilityResolver(this);
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table(), compatibility != null, compatibility);
            ExcelPivotParts.MarkInspectedPivotPayload(this);
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>Writes the root element back to the part. Package trees are written when the package saves.</summary>
        internal void SaveRoot() {
            if (_worksheet != null) _worksheet.SaveWorksheetMetadata();
        }

        /// <summary>Replaces the part's content with <paramref name="markup"/> and returns its new root.</summary>
        internal OfficeXmlNode SetRootMarkup(byte[] markup) {
            if (_part == null) throw new InvalidOperationException("There is no part.");
            RestoreUnloadedMetadata(markup);
            return Root;
        }

        /// <summary>Attaches table markup as the part's root for editing.</summary>
        internal OfficeXmlNode SetTableRoot(OfficeXmlNode markup) {
            ExcelPackagePart part = Required;
            byte[] bytes = markup.OuterXmlPreservingMarkup();
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, part.Package.Opc.Namespaces);
            part.Package.SetTree(part, tree);
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>Opens the part's bytes for reading, with edits held in its tree written out.</summary>
        internal Stream OpenRead() {
            ExcelPackagePart part = Required;
            if (part.Package.Opc.HasPartXmlEdits(part.Name) || part.Package.ParsedTree(part) is { IsChanged: true }) {
                return new MemoryStream(ReadCurrentBytes(), writable: false);
            }
            return part.Package.OpenRead(part);
        }

        /// <summary>Opens a stream whose bytes replace the part's content when it is disposed.</summary>
        internal Stream OpenWrite() => new ReplacingStream(this);

        private sealed class ReplacingStream : MemoryStream {
            private readonly ExcelPartRef _part;
            private bool _done;

            internal ReplacingStream(ExcelPartRef part) => _part = part;

            protected override void Dispose(bool disposing) {
                if (disposing && !_done) {
                    _done = true;
                    _part.Feed(ToArray());
                }
                base.Dispose(disposing);
            }
        }

        /// <summary>Reads the current worksheet, including changes still held in its grid.</summary>
        internal Stream OpenWorksheetSnapshot() {
            if (Kind != ExcelPartKind.Worksheet || !ExcelSheet.TryGetLoadedGrid(this, out ExcelWorksheetGrid grid)) return OpenRead();
            var snapshot = new MemoryStream();
            try {
                using (grid.EnterRead()) ExcelSheet.WriteWorksheet(grid, snapshot);
                snapshot.Position = 0;
                return snapshot;
            } catch {
                snapshot.Dispose();
                throw;
            }
        }

        internal bool TryGetWorksheetGrid(out ExcelWorksheetGrid grid) {
            grid = null!;
            return Kind == ExcelPartKind.Worksheet && ExcelSheet.TryGetLoadedGrid(this, out grid);
        }

        /// <summary>The part's bytes, with edits held in its tree written out.</summary>
        internal byte[] ReadAllBytes() => ReadCurrentBytes();

        private byte[] ReadCurrentBytes() {
            ExcelPackagePart part = Required;
            OfficeXmlTree? tree = part.Package.ParsedTree(part);
            if (tree != null && (tree.IsChanged || part.Package.Opc.HasPartXmlEdits(part.Name))) {
                using OfficePooledBytes serialized = part.Package.Opc.ReadPart(part.Name, serializeParsedXml: true);
                var copy = new byte[serialized.Length];
                Buffer.BlockCopy(serialized.Array, 0, copy, 0, serialized.Length);
                return copy;
            }
            return part.Package.ReadBytes(part);
        }

        /// <summary>Replaces the part's bytes; a parsed root is read again on next use.</summary>
        internal void Feed(byte[] data) => Required.Package.SetBytes(Required, data);

        internal void Feed(Stream stream) {
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            Feed(copy.ToArray());
        }

        internal IEnumerable<ExcelPartRef> ParentParts() {
            if (_part == null) yield break;
            foreach (ExcelPackagePart parent in _part.Package.ParentParts(_part)) yield return new ExcelPartRef(parent);
        }

        /// <summary>Reads the current XML element as text for serializers that write textual fragments.</summary>
        internal static string ReadMarkupText(OfficeXmlNode node) => Encoding.UTF8.GetString(node.OuterXmlPreservingMarkup());

        /// <summary>Writes the current XML root into an existing XML writer.</summary>
        internal static void WriteMarkup(OfficeXmlNode root, XmlWriter writer) {
            var markup = new ExcelPartBuffer();
            try {
                root.WriteOuterXmlPreservingMarkup(markup);
                using var source = new MemoryStream(markup.Buffer, 0, markup.ContentLength, writable: false);
                using XmlReader reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
                reader.MoveToContent();
                writer.WriteNode(reader, true);
            } finally {
                markup.Release();
            }
        }

        /// <summary>
        /// Writes a whole part from its root, keeping carriage returns as character references. The tree writes its own
        /// UTF-8, so a large part is not parsed again on the way out.
        /// </summary>
        internal static void WritePartMarkup(OfficeXmlNode root, Stream destination) {
            destination.Write(PartDeclaration, 0, PartDeclaration.Length);
            root.WriteOuterXmlPreservingMarkup(destination);
        }

        private static readonly byte[] PartDeclaration = Encoding.ASCII.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?>");

        /// <summary>Replaces the part's bytes with the markup of <paramref name="root"/>, which may be the part's own root.</summary>
        /// <param name="root">The root element to write.</param>
        /// <param name="expectedLength">About how many bytes the markup takes, so the buffer does not grow step by step.</param>
        internal void SavePartMarkup(OfficeXmlNode root, long expectedLength) {
            var markup = new ExcelPartBuffer();
            try {
                markup.EnsureCapacity((int)Math.Min(expectedLength, 1 << 30));
                WritePartMarkup(root, markup);
                var content = new byte[markup.ContentLength];
                Buffer.BlockCopy(markup.Buffer, 0, content, 0, content.Length);
                Feed(content);
            } finally {
                markup.Release();
            }
        }

        /// <summary>Writes the root's child elements in order through <paramref name="writeElement"/>.</summary>
        internal static void WriteMaterializedChildren(OfficeXmlNode root, XmlWriter writer, Action<OfficeXmlNode> writeElement) {
            foreach (OfficeXmlNode child in root.Children()) writeElement(child);
        }

        /// <summary>Reads the worksheet's column definitions.</summary>
        internal static IEnumerable<OfficeXmlNode> ReadMaterializedColumnDefinitions(OfficeXmlNode worksheet) =>
            worksheet.Descendants(OfficeXmlNamespaces.SpreadsheetML, "col");

        internal bool HasDataPartReferences {
            get {
                if (_part == null) return false;
                foreach (ExcelRelationship relationship in _part.Package.Relationships(_part.Name)) {
                    if (ExcelPackage.IsDataPartReference(relationship)) return true;
                }
                return false;
            }
        }

        internal IEnumerable<(string Id, string Type, string Target, bool External)> ReferenceRelationships() =>
            _part == null ? Enumerable.Empty<(string, string, string, bool)>() : ReadReferenceRelationships(_part.Package, _part.Name);

        /// <summary>The external relationships and then the hyperlink relationships of a part, or of the package for null.</summary>
        internal static IEnumerable<(string Id, string Type, string Target, bool External)> ReadReferenceRelationships(ExcelPackage package, string? source) {
            IReadOnlyList<ExcelRelationship> relationships = package.Relationships(source);
            foreach (ExcelRelationship relationship in relationships) {
                if (relationship.IsExternal && !ExcelPackage.IsReferenceRelationship(relationship))
                    yield return (relationship.Id, relationship.Type, relationship.Target, true);
            }
            foreach (ExcelRelationship relationship in relationships) {
                if (ExcelPackage.IsReferenceRelationship(relationship))
                    yield return (relationship.Id, relationship.Type, relationship.Target, relationship.IsExternal);
            }
        }

        internal IEnumerable<(string Id, string Type, string Target)> FingerprintReferenceRelationships() {
            if (_part == null) yield break;
            List<ExcelRelationship> relationships = _part.Package.Relationships(_part.Name).ToList();
            foreach (ExcelRelationship relationship in relationships.Where(item => item.IsExternal && !ExcelPackage.IsReferenceRelationship(item))
                .OrderBy(item => item.Id, StringComparer.Ordinal))
                yield return (relationship.Id, relationship.Type, relationship.Target);
            foreach (ExcelRelationship relationship in relationships.Where(ExcelPackage.IsReferenceRelationship).OrderBy(item => item.Id, StringComparer.Ordinal))
                yield return (relationship.Id, "hyperlink", relationship.Target);
        }

        // ---- Relationships ----------------------------------------------------------------------------------------

        private IEnumerable<(string Id, ExcelPackagePart Part)> RelatedParts() =>
            _part == null ? Enumerable.Empty<(string, ExcelPackagePart)>() : _part.Package.RelatedParts(_part.Name, Kind);

        /// <summary>The internal part a relationship id targets, or none.</summary>
        internal ExcelPartRef GetPartById(string? id) {
            if (_part == null || string.IsNullOrEmpty(id)) return default;
            foreach ((string relationshipId, ExcelPackagePart part) in RelatedParts()) {
                if (string.Equals(relationshipId, id, StringComparison.Ordinal)) return new ExcelPartRef(part);
            }
            return default;
        }

        /// <summary>The internal target of a required relationship.</summary>
        internal ExcelPartRef GetRequiredPartById(string id) {
            ExcelPartRef part = GetPartById(id);
            return part.Exists ? part : throw new InvalidDataException("The workbook refers to a part that it does not contain (relationship '" + id + "').");
        }

        /// <summary>The relationship id under which this part relates to <paramref name="child"/>, or null.</summary>
        internal string? GetIdOfPart(ExcelPartRef child) {
            if (_part == null || child._part == null) return null;
            foreach ((string id, ExcelPackagePart part) in RelatedParts()) {
                if (ReferenceEquals(part, child._part)) return id;
            }
            return null;
        }

        /// <summary>The parts this part relates to, with their relationship ids, in relationship order.</summary>
        internal IEnumerable<(string Id, ExcelPartRef Part)> Parts {
            get {
                foreach ((string id, ExcelPackagePart part) in RelatedParts()) yield return (id, new ExcelPartRef(part));
            }
        }

        /// <summary>The related parts of one kind, in relationship order.</summary>
        internal IEnumerable<ExcelPartRef> PartsOfKind(ExcelPartKind kind) {
            foreach ((_, ExcelPackagePart part) in RelatedParts()) {
                var related = new ExcelPartRef(part);
                if (related.Kind == kind) yield return related;
            }
        }

        /// <summary>The first related part of one kind, or none.</summary>
        internal ExcelPartRef FirstPartOfKind(ExcelPartKind kind) {
            if (_part == null) return default;
            ExcelPackagePart? part = _part.Package.FirstRelatedPart(_part, Kind, kind);
            return part == null ? default : new ExcelPartRef(part);
        }

        /// <summary>The drawing part of a worksheet or chartsheet, or none.</summary>
        internal ExcelPartRef Drawings => Kind is ExcelPartKind.Worksheet or ExcelPartKind.Chartsheet ? FirstPartOfKind(ExcelPartKind.Drawings) : default;

        /// <summary>The theme part of the workbook, or none.</summary>
        internal ExcelPartRef Theme => Kind == ExcelPartKind.Workbook ? FirstPartOfKind(ExcelPartKind.Theme) : default;

        /// <summary>Adds a new part of a kind that has a fixed content type, related under a new or given id.</summary>
        internal ExcelPartRef AddNewPart(ExcelPartKind kind, string? id = null) {
            ExcelPackagePart part = _part ?? throw new InvalidOperationException("There is no part to add a part to.");
            ExcelPackagePartType type = ExcelPackagePartTypes.Get(kind);
            if (type.ContentType == null) throw new NotSupportedException("Parts of kind " + kind + " are added with a content type.");
            if (kind == ExcelPartKind.CustomXml && id != null) throw new NotSupportedException("Custom XML parts are added under a new id.");
            return new ExcelPartRef(part.Package.AddPart(part.Name, type, id: id));
        }

        internal ExcelPartRef AddExtendedPart(string relationshipType, string contentType, string extension, string? id = null) {
            ExcelPackagePart part = Required;
            return new ExcelPartRef(part.Package.AddPart(part.Name, ExcelPackagePartTypes.Get(ExcelPartKind.Extended), contentType, id,
                extension, relationshipType));
        }

        /// <summary>Whether both parts live in the same package.</summary>
        internal bool InSamePackageAs(ExcelPartRef other) =>
            _part != null && other._part != null && ReferenceEquals(_part.Package, other._part.Package);

        /// <summary>Relates an existing part of the same package from this part.</summary>
        internal ExcelPartRef AddRelatedPart(ExcelPartRef related, string? id = null) {
            ExcelPackagePart part = Required, target = related.Required;
            if (!ReferenceEquals(part.Package, target.Package)) throw new InvalidOperationException("The part belongs to another package.");
            string? existing = GetIdOfPart(related);
            if (existing != null && (id == null || id == existing)) return related;
            string type = target.RelationshipType ?? ExcelPackagePartTypes.RelationshipTypeOf(related.Kind);
            part.Package.AddRelationship(part.Name, type, OfficeOpcPartNames.GetRelativeTarget(part.Name, target.Name), external: false, id);
            return related;
        }

        internal ExcelPartRef AddBinaryPart(ExcelPartKind kind, string contentType, string id) => kind switch {
            ExcelPartKind.Image or ExcelPartKind.EmbeddedPackage =>
                new ExcelPartRef(Required.Package.AddPart(Required.Name, ExcelPackagePartTypes.Get(kind), contentType, id)),
            _ => throw new NotSupportedException("Unexpected binary part kind " + kind + ".")
        };

        internal void AddExternalReference(string relationshipType, Uri target, string id) =>
            Required.Package.AddRelationship(Required.Name, relationshipType, TargetText(target), external: true, id);

        internal void FeedMetadata(string xml) => Feed(Encoding.UTF8.GetBytes(xml));

        internal void RestoreUnloadedMetadata(byte[] bytes) => Feed(bytes);

        internal void MeasureLoadedRoot(long maximumCharacters) {
            if (_part != null && _part.Package.ParsedTree(_part) is { } tree)
                ExcelSheet.MeasureMutationSnapshotRoot(new OfficeXmlNode(tree, tree.Root), maximumCharacters, maximumCharacters);
        }

        internal static OfficeXmlNode CloneSnapshotRoot(OfficeXmlNode root) {
            byte[] bytes = root.OuterXmlPreservingMarkup();
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, root.Tree?.Namespaces ?? new OfficeXmlNamespaces.Table());
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>Makes a snapshot root the part's root again.</summary>
        internal void AttachSnapshotRoot(OfficeXmlNode root) {
            ExcelPackagePart part = Required;
            if (root.Tree is not { } tree || root.Node != tree.Root) {
                byte[] bytes = root.OuterXmlPreservingMarkup();
                tree = OfficeXmlTree.Parse(bytes, bytes.Length, part.Package.Opc.Namespaces);
            }
            part.Package.SetTree(part, tree);
        }

        /// <summary>The root of a shared string part, created as an empty table when the part has none.</summary>
        internal OfficeXmlNode EnsureSharedStringRoot() {
            OfficeXmlNode root = Root;
            if (root.Exists) return root;
            ExcelPackagePart part = Required;
            OfficeXmlTree tree = OfficeXmlTree.Create(part.Package.Opc.Namespaces, OfficeXmlNamespaces.SpreadsheetML, "sst");
            part.Package.SetTree(part, tree);
            return new OfficeXmlNode(tree, tree.Root);
        }

        internal void AttachSharedStringSnapshot(byte[] xml) {
            ExcelPackagePart part = Required;
            part.Package.SetTree(part, OfficeXmlTree.Parse(xml, xml.Length, part.Package.Opc.Namespaces));
        }

        internal bool HasWrittenPivotSnapshot => ExcelPivotParts.HasWrittenPivotPayload(this);

        internal void RestoreSnapshotPayload(byte[] bytes, bool pivot, bool wasWrittenPivot) {
            if (pivot) ExcelPivotParts.ClearPivotXml(this);
            Feed(bytes);
            if (wasWrittenPivot) ExcelPivotParts.MarkWrittenPivotPayload(this);
        }

        internal ExcelWorksheetGrid LoadGridFromSnapshot(Stream source) {
            ExcelPackagePart part = Required;
            var result = ExcelWorksheetGridReader.Load(source);
            OfficeXmlTree shell = ExcelSheet.CreateWorksheetShellTree(part.Package.Opc.Namespaces, result.WorksheetShell);
            part.Package.SetTree(part, shell);
            result.Grid.Metadata = new OfficeXmlNode(shell, shell.Root);
            return result.Grid;
        }

        internal ExcelPartRef AddVmlImagePart(string contentType, string extension) => AddImagePartWithExtension(contentType, extension, any: true);

        /// <summary>Adds an image part with the given content type to a drawing or chart part.</summary>
        internal ExcelPartRef AddImagePart(string contentType, string? id = null) {
            if (Kind is not (ExcelPartKind.Drawings or ExcelPartKind.Chart))
                throw new NotSupportedException("Image parts are added to drawing and chart parts.");
            return new ExcelPartRef(Required.Package.AddPart(Required.Name, ExcelPackagePartTypes.Get(ExcelPartKind.Image), contentType, id));
        }

        /// <summary>Removes the relationship to a related part, deleting it when nothing else relates to it.</summary>
        internal void DeletePart(string id) => Required.Package.DeleteRelatedPart(Required.Name, id);

        internal void DeletePart(ExcelPartRef child) {
            if (_part != null && child._part != null) _part.Package.DeleteRelatedPart(_part.Name, child._part);
        }

        private IEnumerable<ExcelRelationship> HyperlinkRelationships() {
            if (_part == null) yield break;
            foreach (ExcelRelationship relationship in _part.Package.Relationships(_part.Name)) {
                if (ExcelPackage.IsReferenceRelationship(relationship)) yield return relationship;
            }
        }

        /// <summary>
        /// The relationship target as a URI. A target the runtime can't parse, such as <c>mailto:one@</c>, is held under
        /// a placeholder that reads back as the stored text.
        /// </summary>
        internal static Uri ToUri(string target) =>
            Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri : new UnparsedTargetUri(target);

        /// <summary>The text to store as a relationship target for <paramref name="uri"/>.</summary>
        internal static string TargetText(Uri uri) => uri is UnparsedTargetUri unparsed ? unparsed.Target : uri.OriginalString;

        private sealed class UnparsedTargetUri : Uri {
            internal UnparsedTargetUri(string target) : base("rewritten://" + Guid.NewGuid().ToString("D")) => Target = target;

            internal string Target { get; }

            public override string ToString() => Target;
        }

        /// <summary>
        /// The target of an external relationship, or of an internal hyperlink relationship, with this id; null when
        /// the part has none.
        /// </summary>
        internal Uri? GetHyperlinkUri(string id, bool externalOnly) {
            foreach (ExcelRelationship relationship in HyperlinkRelationships()) {
                if (relationship.Id == id && (!externalOnly || relationship.IsExternal)) return ToUri(relationship.Target);
            }
            return null;
        }

        internal IEnumerable<(string Id, Uri Target, bool IsExternal)> Hyperlinks() {
            foreach (ExcelRelationship relationship in HyperlinkRelationships()) {
                yield return (relationship.Id, ToUri(relationship.Target), relationship.IsExternal);
            }
        }

        internal void AddHyperlink(Uri target, bool isExternal, string id) =>
            Required.Package.AddRelationship(Required.Name, ExcelPackagePartTypes.HyperlinkRelationshipType, TargetText(target), isExternal, id);

        internal IEnumerable<string> RelationshipIds() {
            if (_part == null) yield break;
            foreach (ExcelRelationship relationship in _part.Package.Relationships(_part.Name)) yield return relationship.Id;
        }

        internal string AddExternalHyperlink(Uri target) =>
            Required.Package.AddRelationship(Required.Name, ExcelPackagePartTypes.HyperlinkRelationshipType, TargetText(target), external: true);

        internal string AddExternalHyperlink(Uri target, string id) =>
            Required.Package.AddRelationship(Required.Name, ExcelPackagePartTypes.HyperlinkRelationshipType, TargetText(target), external: true, id);

        /// <summary>Whether the part has a hyperlink relationship with this id.</summary>
        internal bool HasHyperlink(string id) {
            foreach (ExcelRelationship relationship in HyperlinkRelationships()) {
                if (relationship.Id == id) return true;
            }
            return false;
        }

        /// <summary>Removes the hyperlink relationship with this id.</summary>
        internal void RemoveHyperlink(string id) {
            if (HasHyperlink(id)) Required.Package.RemoveRelationship(Required.Name, id);
        }

        internal void RemoveUnreferencedHyperlinks(ISet<string> referencedIds) {
            foreach (ExcelRelationship relationship in HyperlinkRelationships().ToArray()) {
                if (!referencedIds.Contains(relationship.Id)) Required.Package.RemoveRelationship(Required.Name, relationship.Id);
            }
        }

        /// <summary>The target of an external relationship with this id, or null.</summary>
        internal Uri? GetExternalRelationshipUri(string id) => GetExternalRelationship(id)?.Target;

        /// <summary>The type and target of an external relationship with this id.</summary>
        internal (string Type, Uri Target)? GetExternalRelationship(string id) {
            if (_part == null) return null;
            foreach (ExcelRelationship relationship in _part.Package.Relationships(_part.Name)) {
                if (relationship.Id == id && relationship.IsExternal && !ExcelPackage.IsReferenceRelationship(relationship))
                    return (relationship.Type, ToUri(relationship.Target));
            }
            return null;
        }

        internal void DeleteExternalRelationshipIfPresent(string id) {
            if (GetExternalRelationship(id) != null) Required.Package.RemoveRelationship(Required.Name, id);
        }

        // ---- Chart utilities --------------------------------------------------------------------------------------

        /// <summary>The workbook part of the package this part belongs to, or none.</summary>
        internal ExcelPartRef PackageWorkbook => _part?.Package.MainPart is { } workbook ? new ExcelPartRef(workbook) : default;

        // ---- Worksheet drawings and images -----------------------------------------------------------------------

        /// <summary>The sheet's <c>drawing</c> element in its worksheet, or none.</summary>
        internal static OfficeXmlNode WorksheetDrawingElement(ExcelSheet sheet) =>
            sheet.WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "drawing");

        /// <summary>Links the worksheet to its drawing part by inserting <c>drawing r:id</c> in worksheet schema order.</summary>
        internal static void LinkWorksheetDrawing(ExcelSheet sheet, string relationshipId) {
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            OfficeXmlNode drawing = ExcelSheet.InsertWorksheetElement(worksheet, "drawing");
            drawing.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
        }

        /// <summary>Writes the sheet's worksheet element back to its part.</summary>
        internal static void SaveWorksheetElement(ExcelSheet sheet) { }

        /// <summary>Whether the workbook package was opened for reading only.</summary>
        internal static bool IsReadOnlyPackage(ExcelDocument document) => document.WorkbookPartRoot.IsReadOnly;

        /// <summary>The first worksheet part this part is related from, or none.</summary>
        internal ExcelPartRef ParentWorksheet {
            get {
                foreach (ExcelPartRef parent in ParentParts()) {
                    if (parent.Kind == ExcelPartKind.Worksheet) return parent;
                }
                return default;
            }
        }

        /// <summary>The column and row geometry of this worksheet part; the default geometry for none.</summary>
        internal Utilities.ExcelWorksheetGeometryIndex CreateWorksheetGeometry() => CreateGeometryIndex(this);

        /// <summary>Adds an image part with this content type and file extension to a drawing part.</summary>
        internal ExcelPartRef AddImagePartWithExtension(string contentType, string extension) =>
            AddImagePartWithExtension(contentType, extension, any: false);

        private ExcelPartRef AddImagePartWithExtension(string contentType, string extension, bool any) {
            if (!any && Kind != ExcelPartKind.Drawings) throw new NotSupportedException("Image parts with an extension are added to drawing parts.");
            return new ExcelPartRef(Required.Package.AddPart(Required.Name, ExcelPackagePartTypes.Get(ExcelPartKind.Image), contentType,
                extension: extension));
        }

        /// <summary>
        /// The id of an external hyperlink relationship whose target is written exactly as <paramref name="uri"/>, added
        /// when there is none.
        /// </summary>
        internal string GetOrAddExternalHyperlinkWithSameText(Uri uri) {
            foreach (ExcelRelationship relationship in HyperlinkRelationships()) {
                if (relationship.IsExternal && string.Equals(relationship.Target, TargetText(uri), StringComparison.Ordinal)) return relationship.Id;
            }
            return AddExternalHyperlink(uri);
        }

        /// <summary>This chart part as the shared chart reader and writer take it.</summary>
        internal IOfficeChartPart AsChartPart() =>
            _chart ?? (Kind == ExcelPartKind.Chart ? new ExcelOwnedChartPart(this) : throw new InvalidOperationException("The part is not a chart part."));

        /// <summary>The column and row geometry of a worksheet part; the default geometry for none.</summary>
        internal static Utilities.ExcelWorksheetGeometryIndex CreateGeometryIndex(ExcelPartRef worksheet, double? maximumDigitWidth = null) {
            double digitWidth = maximumDigitWidth ?? GetMaximumDigitWidth(worksheet);
            double rowHeight = Utilities.ExcelDefaultCellSizes.GetRowHeightPoints(Utilities.ExcelColumnGeometry.ReadWorkbookFont(worksheet));
            if (worksheet.Kind != ExcelPartKind.Worksheet) return Utilities.ExcelWorksheetGeometryIndex.Create(default, digitWidth);
            ExcelWorksheetGrid? grid = worksheet._worksheet?.GetOrCreateSheetData();
            if (grid != null || ExcelSheet.TryGetLoadedGrid(worksheet, out grid)) {
                return Utilities.ExcelWorksheetGeometryIndex.Create(grid.Metadata, grid.Root, digitWidth, unstatedRowHeight: rowHeight);
            }
            using Stream source = worksheet.OpenRead();
            var buffer = new ExcelPartBuffer();
            try {
                buffer.ReadFrom(source);
                OfficeXmlNode layout = ExcelWorksheetLayoutProjection.Read(buffer.Buffer, buffer.ContentLength, new OfficeXmlNamespaces.Table());
                return Utilities.ExcelWorksheetGeometryIndex.Create(layout, digitWidth, unstatedRowHeight: rowHeight);
            } finally {
                buffer.Release();
            }
        }

        /// <summary>The maximum digit width of a worksheet part's default font.</summary>
        internal static double GetMaximumDigitWidth(ExcelPartRef worksheet) => Utilities.ExcelColumnGeometry.GetMaximumDigitWidth(worksheet);

        /// <summary>The largest <c>xdr:cNvPr</c> id in a worksheet drawing.</summary>
        internal uint MaxDrawingId() {
            uint max = 0;
            OfficeXmlNode root = Kind == ExcelPartKind.Drawings ? Root : default;
            if (root.IsNone) return max;
            foreach (OfficeXmlNode properties in root.Descendants(OfficeXmlNamespaces.SpreadsheetDrawing, "cNvPr")) {
                if (properties.UInt32Attribute("id") is uint id && id > max) max = id;
            }
            return max;
        }

        // ---- Identity ---------------------------------------------------------------------------------------------

        public bool Equals(ExcelPartRef other) => ReferenceEquals(_part, other._part);
        public override bool Equals(object? obj) => obj is ExcelPartRef other && Equals(other);
        public override int GetHashCode() => _part == null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_part);
        public static bool operator ==(ExcelPartRef left, ExcelPartRef right) => left.Equals(right);
        public static bool operator !=(ExcelPartRef left, ExcelPartRef right) => !left.Equals(right);

        /// <summary>The chart part a relationship id targets. Throws when the id is unknown or targets another kind of part.</summary>
        internal ExcelPartRef GetChartPartById(string id) {
            ExcelPartRef part = GetRequiredPartById(id);
            return part.Kind == ExcelPartKind.Chart ? part : throw new InvalidDataException("The relationship '" + id + "' does not target a chart part.");
        }

        /// <summary>The styles part of the workbook, or none.</summary>
        internal ExcelPartRef WorkbookStyles => Kind == ExcelPartKind.Workbook ? FirstPartOfKind(ExcelPartKind.WorkbookStyles) : default;

        internal ExcelPartRef WorkbookSharedStrings => Kind == ExcelPartKind.Workbook ? FirstPartOfKind(ExcelPartKind.SharedStrings) : default;

        // ---- Pivot payloads ---------------------------------------------------------------------------------------

        internal T? ReadPivotXml<T>(bool cacheLoad = true) where T : PivotXml.Element, new() =>
            _part == null ? null : ExcelPivotParts.Read<T>(this, cacheLoad);

        /// <summary>Writes a pivot part; <paramref name="content"/> holds the same markup when it was already written to check it.</summary>
        internal void WritePivotXml(PivotXml.Element root, byte[]? content = null) => ExcelPivotParts.WritePivotXml(this, root, content);

        internal Stream OpenPivotRecordsForWrite() {
            ExcelPivotParts.ClearPivotXml(this);
            ExcelPivotParts.MarkWrittenPivotPayload(this);
            return OpenWrite();
        }
    }

    /// <summary>A chart part of the workbook package for the shared chart reader and writer.</summary>
    internal sealed class ExcelOwnedChartPart : IOfficeChartPart {
        private readonly ExcelPartRef _part;

        internal ExcelOwnedChartPart(ExcelPartRef part) => _part = part;

        public OfficeXmlNode ChartSpace {
            get {
                if (_part.Package is not { } package || _part.PackagePart is not { } part) return default;
                OfficeXmlTree? tree = package.Tree(part);
                return tree == null ? default : new OfficeXmlNode(tree, tree.Root);
            }
        }

        public IReadOnlyList<Func<Stream>> ChartStyles(int limit) =>
            _part.PartsOfKind(ExcelPartKind.ChartStyle).Take(limit).Select(style => (Func<Stream>)style.OpenRead).ToList();

        public IReadOnlyList<Func<Stream>> ChartColors(int limit) =>
            _part.PartsOfKind(ExcelPartKind.ChartColorStyle).Take(limit).Select(colors => (Func<Stream>)colors.OpenRead).ToList();

        // Workbooks have no color map of their own: scheme colors map one to one.
        public OfficeXmlNode HostColorMap => default;

        public OfficeXmlNode HostFontScheme {
            get {
                var visited = new HashSet<ExcelPartRef>();
                var queue = new Queue<ExcelPartRef>(_part.ParentParts());
                while (queue.Count > 0 && visited.Count < 16) {
                    ExcelPartRef owner = queue.Dequeue();
                    if (!visited.Add(owner)) continue;
                    if (owner.Kind == ExcelPartKind.Workbook) {
                        OfficeXmlNode theme = owner.Theme.Root;
                        return theme.Child(OfficeXmlNamespaces.DrawingML, "themeElements").Child(OfficeXmlNamespaces.DrawingML, "fontScheme");
                    }
                    foreach (ExcelPartRef parent in owner.ParentParts()) queue.Enqueue(parent);
                }
                return default;
            }
        }

        public IReadOnlyList<IOfficeChartEmbeddedPackage> EmbeddedPackages(int limit) {
            var packages = new List<IOfficeChartEmbeddedPackage>();
            foreach ((string id, ExcelPartRef part) in _part.Parts) {
                if (packages.Count >= limit) break;
                if (part.Kind == ExcelPartKind.EmbeddedPackage) packages.Add(new EmbeddedPackage(id, part));
            }
            return packages;
        }

        public bool IsExternalRelationship(string? id) => _part.ReferenceRelationships().Any(relationship => relationship.External && relationship.Id == id);

        // The chart space is the part's tree, which the package writes when it saves.
        public void MarkEdited() { }

        private sealed class EmbeddedPackage : IOfficeChartEmbeddedPackage {
            private readonly ExcelPartRef _part;

            internal EmbeddedPackage(string relationshipId, ExcelPartRef part) {
                RelationshipId = relationshipId;
                _part = part;
            }

            public string RelationshipId { get; }
            public string ContentType => _part.ContentType;
            public Stream OpenRead() => _part.OpenRead();
            public void Replace(byte[] data) => _part.Feed(data);
        }
    }
}
