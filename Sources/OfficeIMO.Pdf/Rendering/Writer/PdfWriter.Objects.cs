using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static int AddObject(System.Collections.Generic.IList<byte[]> list, string body) {
        PdfVisualResourceCache? cache = (list as IPdfObjectStore)?.VisualResources;
        string? key = PdfVisualResourceCache.IsVisualDictionary(body) ? PdfVisualResourceCache.Hash(body) : null;
        if (key != null && cache != null && cache.TryGet(key, out int existingId)) return existingId;
        int id = list.Count + 1;
        list.Add(PdfObjectBytes.WrapIndirectObject(id, body));
        if (key != null) cache?.Add(key, id);
        return id;
    }

    /// <summary>Adds an object that stays outside object streams, such as the document catalog.</summary>
    private static int AddUnpackedObject(IPdfObjectStore list, string body) {
        if (list is not PdfForwardOnlyObjectStore forwardOnlyStore) return AddObject(list, body);
        int id = forwardOnlyStore.Count + 1;
        forwardOnlyStore.AddUnpacked(PdfObjectBytes.WrapIndirectObject(id, body));
        return id;
    }

    private static int ReserveObject(System.Collections.Generic.IList<byte[]> list) {
        if (list is PdfForwardOnlyObjectStore forwardOnlyStore) {
            return forwardOnlyStore.Reserve();
        }
        return AddObject(list, "<< >>\n");
    }

    private static void ReplaceObject(System.Collections.Generic.IList<byte[]> list, int id, string body) {
        Guard.NotNull(list, nameof(list));
        if (id < 1 || id > list.Count) {
            throw new ArgumentOutOfRangeException(nameof(id), "PDF object id is outside the current object table.");
        }

        list[id - 1] = PdfObjectBytes.WrapIndirectObject(id, body);
    }

    private static void ReplaceObject(System.Collections.Generic.IList<byte[]> list, int id, System.Text.StringBuilder body) {
        Guard.NotNull(list, nameof(list));
        if (id < 1 || id > list.Count) {
            throw new ArgumentOutOfRangeException(nameof(id), "PDF object id is outside the current object table.");
        }

        list[id - 1] = PdfObjectBytes.WrapIndirectObject(id, body);
    }

    private static int AddStreamObject(System.Collections.Generic.IList<byte[]> list, byte[] content) {
        Guard.NotNull(content, nameof(content));
        return AddStreamObject(
            list,
            "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>",
            content);
    }

    // A character map is repetitive text, so it compresses with the content it describes.
    private static int AddToUnicodeStreamObject(System.Collections.Generic.IList<byte[]> list, byte[] map, PdfCreateOptions options) =>
        options.CompressContentStreams ? AddFlateStreamObject(list, map) : AddStreamObject(list, map);

    private static int AddCompressedFlateStreamObject(System.Collections.Generic.IList<byte[]> list, byte[] compressed) =>
        AddStreamObject(
            list,
            "<< /Length " + compressed.Length.ToString(CultureInfo.InvariantCulture) + " /Filter /FlateDecode >>",
            compressed);

    private static int AddFlateStreamObject(System.Collections.Generic.IList<byte[]> list, byte[] content) {
        Guard.NotNull(content, nameof(content));
        byte[] compressed = DeflateZlib(content);
        return AddStreamObject(
            list,
            "<< /Length " + compressed.Length.ToString(CultureInfo.InvariantCulture) + " /Filter /FlateDecode >>",
            compressed);
    }

    private static int AddFlateStreamObject(System.Collections.Generic.IList<byte[]> list, byte[] content, string extraDictionaryEntries) {
        Guard.NotNull(content, nameof(content));
        Guard.NotNull(extraDictionaryEntries, nameof(extraDictionaryEntries));
        byte[] compressed = DeflateZlib(content);
        string trimmedEntries = extraDictionaryEntries.Trim();
        string entries = trimmedEntries.Length == 0 ? string.Empty : " " + trimmedEntries;
        return AddStreamObject(
            list,
            "<< /Length " + compressed.Length.ToString(CultureInfo.InvariantCulture) + entries + " /Filter /FlateDecode >>",
            compressed);
    }

    private static int AddStreamObject(System.Collections.Generic.IList<byte[]> list, string dictionary, byte[] content) {
        Guard.NotNull(content, nameof(content));
        Guard.NotNullOrWhiteSpace(dictionary, nameof(dictionary));

        // These writer-owned dictionaries have exactly one direct /Length entry.
        // Metadata is deliberately excluded: PDF/A XMP packets remain unfiltered.
        if (PdfVisualResourceCache.ShouldCompressStream(dictionary)) {
            string lengthEntry = " /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " ";
            int lengthIndex = dictionary.IndexOf(lengthEntry, StringComparison.Ordinal);
            if (lengthIndex < 0) throw new InvalidOperationException("Generated stream has no matching direct length.");
            content = DeflateZlib(content);
            dictionary = dictionary.Substring(0, lengthIndex) + " /Filter /FlateDecode /Length " +
                content.Length.ToString(CultureInfo.InvariantCulture) + " " + dictionary.Substring(lengthIndex + lengthEntry.Length);
        }
        PdfVisualResourceCache? cache = (list as IPdfObjectStore)?.VisualResources;
        string? key = cache != null && PdfVisualResourceCache.IsShareableStream(dictionary)
            ? PdfVisualResourceCache.Hash(dictionary, content) : null;
        if (key != null && cache!.TryGet(key, out int sharedId)) return sharedId;
        int id = list.Count + 1;
        if (list is PdfObjectStore objectStore) {
            objectStore.AddSegments(PdfObjectBytes.CreateStreamObjectSegments(id, dictionary, content));
        } else if (list is PdfForwardOnlyObjectStore forwardOnlyStore) {
            forwardOnlyStore.AddSegments(PdfObjectBytes.CreateStreamObjectSegments(id, dictionary, content));
        } else {
            list.Add(PdfObjectBytes.WrapStreamObject(id, dictionary, content));
        }
        if (key != null) cache!.Add(key, id);
        return id;
    }

    private static byte[] DeflateZlib(byte[] data) => DeflateZlib(data, CancellationToken.None);

    private static byte[] DeflateZlib(byte[] data, CancellationToken cancellationToken) {
        return PdfFlateEncoder.Compress(data, cancellationToken);
    }

    private static byte[] ToArrayWithCancellation(MemoryStream source, CancellationToken cancellationToken) {
        if (!source.TryGetBuffer(out ArraySegment<byte> segment)) return source.ToArray();
        var result = new byte[source.Length];
        CopyBytesWithCancellation(segment.Array!, segment.Offset, result, 0, result.Length, cancellationToken);
        return result;
    }

    private static void CopyBytesWithCancellation(
        byte[] source,
        int sourceOffset,
        byte[] destination,
        int destinationOffset,
        int count,
        CancellationToken cancellationToken) {
        const int chunkSize = 64 * 1024;
        for (int copied = 0; copied < count; copied += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int chunk = Math.Min(chunkSize, count - copied);
            Buffer.BlockCopy(source, sourceOffset + copied, destination, destinationOffset + copied, chunk);
        }
    }

    private sealed class LayoutResult : IDisposable {
        private readonly PdfPageContentStore _contentStore;

        public LayoutResult(PdfPageContentStore contentStore) {
            _contentStore = contentStore;
        }

        public System.Collections.Generic.List<Page> Pages { get; } = new();
        /// <summary>Content store that holds the pages' content and effect groups.</summary>
        public PdfPageContentStore ContentStore => _contentStore;
        /// <summary>SVG Forms shared by the document's pages.</summary>
        public SvgFormRegistry SvgForms { get; set; } = new();
        public bool UsedBold { get; set; }
        public bool UsedItalic { get; set; }
        public bool UsedBoldItalic { get; set; }
        public bool HasTableOfContents { get; set; }
        public System.Collections.Generic.List<SectionBlock> SectionDefinitions { get; } = new();
        public bool PageContentSpilled => _contentStore.IsSpilled;
        public long PeakRetainedPageContentBytes => _contentStore.PeakRetainedMemoryBytes;
        public sealed class Page {
            public PdfCreateOptions Options { get; set; } = null!;
            public int PageGroupId { get; set; }
            public int? RunningContentSectionId { get; set; }
            public HashSet<int>? RunningContentSections { get; set; }
            // Page groups that begin part way down this page. The page counts as the first page
            // of each such group, so a numbering restart applies from the following page.
            public List<(int GroupId, PdfCreateOptions Options)>? ContinuedPageGroups { get; set; }
            public PdfPageContentHandle Content { get; set; }
            public System.Collections.Generic.List<LinkAnnotation> Annotations { get; } = new();
            /// <summary>Laid-out rectangles of anchored runs, in unscaled page coordinates.</summary>
            public System.Collections.Generic.List<PdfLayoutAnchorRectangle> LayoutAnchors { get; } = new();
            /// <summary>Stored in-front drawings and foreground pictures, in z-order, painted before the page's remaining foreground pictures, or null.</summary>
            public PdfPageContentHandle? ForegroundContent { get; set; }
            /// <summary>Stored content drawn over the page after any page scale, such as a markup pane, or null.</summary>
            public PdfPageContentHandle? OverlayContent { get; set; }
            /// <summary>Transform, in PDF page space, applied to all of the page's own content beneath <see cref="OverlayContent"/>, or null.</summary>
            public global::OfficeIMO.Drawing.OfficeTransform? ContentTransform { get; set; }
            public System.Collections.Generic.List<TextAnnotation> TextAnnotations { get; } = new();
            public System.Collections.Generic.List<FreeTextAnnotation> FreeTextAnnotations { get; } = new();
            public System.Collections.Generic.List<HighlightAnnotation> HighlightAnnotations { get; } = new();
            public System.Collections.Generic.List<FormFieldAnnotation> FormFields { get; } = new();
            public System.Collections.Generic.List<PageImage> Images { get; } = new();
            /// <summary>While the page is laid out, writes the shadow of a picture that stands in a line of text; the flag leaves out its artifact marks.</summary>
            public Action<StringBuilder, Page, PageImage, OfficeShadow, bool>? PaintInlineShadow { get; set; }
            /// <summary>While the page is laid out, paints a canvas that stands in a line of text with its top left corner at the given place; the flag leaves out its artifact marks.</summary>
            public Action<StringBuilder, Page, PdfCanvasBlock, double, double, bool>? PaintInlineCanvas { get; set; }
            /// <summary>The frames of inline drawings in lines that are written, whose content is painted once the clip of those lines ends.</summary>
            public System.Collections.Generic.List<InlineFrame>? InlineFrames { get; set; }
            public System.Collections.Generic.List<PageGraphicsState> GraphicsStates { get; } = new();
            public System.Collections.Generic.List<PageShading> Shadings { get; } = new();
            public System.Collections.Generic.List<PageEffectGroup> EffectGroups { get; } = new();
            /// <summary>Shared SVG Forms this page's content draws directly.</summary>
            public System.Collections.Generic.List<SvgFormXObject> SvgForms { get; } = new();
            public System.Collections.Generic.List<PageBookmark> Bookmarks { get; } = new();
            public System.Collections.Generic.List<PageNamedDestination> NamedDestinations { get; } = new();
            public System.Collections.Generic.List<PageSection> Sections { get; } = new();
            public System.Collections.Generic.List<PdfLayerDefinition> Layers { get; } = new();
            public System.Collections.Generic.List<PageStructElement> StructElements { get; } = new();
            public PageStructElement? LastNavigationSource { get; set; }
            public System.Collections.Generic.List<PdfGeneratedDrawingAccessibilityEvidence> Drawings { get; } = new();
            internal SearchableFontSet SearchableFonts { get; } = new();
            public System.Collections.Generic.HashSet<PdfStandardFont> UsedFonts { get; } = new();
            public System.Collections.Generic.HashSet<PdfNamedFontFace> UsedNamedFonts { get; } = new();
            public Dictionary<byte[], OfficeIMO.Drawing.IOfficeBoundedFontProgram> InlineFormGlyphFonts { get; } = new();
            public System.Threading.CancellationToken OperationCancellationToken { get; set; }
            public int? StructParentIndex { get; set; }
            public int NextMarkedContentId { get; set; }
            public int NextInlineImageTokenId { get; set; }
            public bool UsedBold { get; set; }
            public bool UsedItalic { get; set; }
            public bool UsedBoldItalic { get; set; }
            public PdfRunningContentContext? RunningContentContext { get; set; }
            public bool HasDynamicRunningContent { get; set; }
        }

        public string ReadContent(PdfPageContentHandle handle) => _contentStore.Read(handle);

        public int GetContentLength(PdfPageContentHandle handle) => _contentStore.GetLength(handle);

        public PdfPageContentBytes ReadContentBytes(PdfPageContentHandle handle) => _contentStore.ReadBytes(handle);

        public bool TryTakeCompressedContent(PdfPageContentHandle handle, string prefix, out byte[] compressed) =>
            _contentStore.TryTakeCompressed(handle, prefix, out compressed);

        public void Dispose() => _contentStore.Dispose();
    }

    // Page content marks where an inline image draws with a comment line; the page's images replace them in
    // one pass when the content stream is finished. Shared so the writer and the replacement agree on it.
    private const string InlineEffectGroupTokenPrefix = "\n%OIMO_EFFECT_GROUP_";
    private const string InlineImageDrawTokenPrefix = "\n%OIMO_INLINE_IMAGE_";

    private static string AllocateInlineImageDrawToken(LayoutResult.Page page) =>
        InlineImageDrawTokenPrefix + (++page.NextInlineImageTokenId).ToString("D6", System.Globalization.CultureInfo.InvariantCulture) + "\n";

    private abstract class PageAnnotation {
        /// <summary>Belongs to a repeated copy that is a pagination artifact, so it stays out of the structure tree.</summary>
        public bool IsArtifact { get; set; }
        public double X1 { get; set; }
        public double Y1 { get; set; }
        public double X2 { get; set; }
        public double Y2 { get; set; }
        private PdfHighlightQuad? _quad;

        /// <summary>The turned corners, in the order that /QuadPoints uses, or null for an upright rectangle. Moving or clipping the rectangle on its own drops them.</summary>
        public PdfHighlightQuad? Quad => _quad is { } quad && quad.HasBounds(X1, Y1, X2, Y2) ? quad : null;

        /// <summary>The turned corners inside an appearance that starts at the lower left of the rectangle; empty for an upright one.</summary>
        public PdfHighlightQuad[] GetAppearanceQuads() =>
            Quad is { } quad ? new[] { quad.Transform(OfficeTransform.Translate(-X1, -Y1)) } : Array.Empty<PdfHighlightQuad>();

        /// <summary>Turns the corners and fits the rectangle around them.</summary>
        public void Transform(OfficeTransform transform) {
            PdfHighlightQuad quad = (Quad ?? new PdfHighlightQuad(X1, Y2, X2, Y2, X1, Y1, X2, Y1)).Transform(transform);
            (X1, Y1, X2, Y2) = quad.GetBounds();
            _quad = quad.IsUpright ? null : quad;
        }
    }

    private sealed class LinkAnnotation : PageAnnotation {
        public string? Uri { get; set; }
        public string? DestinationName { get; set; }
        public string? Contents { get; set; }
        /// <summary>Marks a laid-out anchor rectangle rather than a link; the page moves these to <see cref="LayoutResult.Page.LayoutAnchors"/>.</summary>
        public string? LayoutAnchor { get; set; }
        /// <summary>How far the line of an anchor rectangle, its paragraph's spacing included, reaches above and below it.</summary>
        public double LineAbove { get; set; }
        public double LineBelow { get; set; }
        /// <summary>The text flow and column that an anchored line, or the space above or below one, was laid out in.</summary>
        public (object Flow, int Column)? LineFlow { get; set; }
        public int? StructParentIndex { get; set; }
        public int? StructElementIndex { get; set; }
        public PageStructElement? StructureParentElement { get; set; }
        public PageImage? LinkedImage { get; set; }
        /// <summary>The equation whose parts this link lies on.</summary>
        public PdfInlineEquation? EquationSource { get; set; }
        public int ObjectId { get; set; }
    }

    private sealed class TextAnnotation : PageAnnotation {
        public string Contents { get; set; } = string.Empty;
        public PdfTextAnnotationIcon Icon { get; set; }
        public global::OfficeIMO.OfficeColor? Color { get; set; }
        public bool Open { get; set; }
        public int ObjectId { get; set; }
    }

    private sealed class FreeTextAnnotation : PageAnnotation {
        public string Contents { get; set; } = string.Empty;
        public double FontSize { get; set; }
        public global::OfficeIMO.OfficeColor TextColor { get; set; }
        public global::OfficeIMO.OfficeColor? BorderColor { get; set; }
        public double BorderWidth { get; set; }
        public global::OfficeIMO.OfficeColor? FillColor { get; set; }
        public OfficeAlignment TextAlignment { get; set; }
        public double Padding { get; set; }
        public double? LineHeight { get; set; }
        public int ObjectId { get; set; }
    }

    private sealed class HighlightAnnotation : PageAnnotation {
        public string Contents { get; set; } = string.Empty;
        public global::OfficeIMO.OfficeColor Color { get; set; }
        public int ObjectId { get; set; }
    }

    private sealed class FormFieldAnnotation {
        public PageStructElement? NavigationTarget { get; set; }
        public double X1 { get; set; }
        public double Y1 { get; set; }
        public double X2 { get; set; }
        public double Y2 { get; set; }
        public FormFieldAnnotationKind Kind { get; set; }
        public string Name { get; set; } = string.Empty;
        /// <summary>Placed content that the name belongs to, or null for a field of the document.</summary>
        public object? NameScope { get; set; }
        public string Value { get; set; } = string.Empty;
        public string? AppearanceValue { get; set; }
        public PdfFormFieldStyle? AppearanceStyle { get; set; }
        public PdfInlineFormField? InlineField { get; set; }
        public InlineFormAppearance? InlineAppearance { get; set; }
        public double? InlineWidgetBaseline { get; set; }
        public double InlineWidgetTextX { get; set; }
        public IReadOnlyList<string> Values { get; set; } = Array.Empty<string>();
        public double FontSize { get; set; }
        // Keep appearance streams in authored coordinates; the widget rectangle scales them.
        public double AppearanceScale { get; set; } = 1D;
        /// <summary>Counterclockwise quarter turn of the widget on the page.</summary>
        public int WidgetRotation { get; set; }
        public bool IsSideways => WidgetRotation is 90 or 270;
        public double AppearanceWidth => (IsSideways ? Y2 - Y1 : X2 - X1) / AppearanceScale;
        public double AppearanceHeight => (IsSideways ? X2 - X1 : Y2 - Y1) / AppearanceScale;
        public bool IsChecked { get; set; }
        public string CheckedValueName { get; set; } = "Yes";
        public string ExportValue { get; set; } = string.Empty;
        public IReadOnlyList<string> Options { get; set; } = Array.Empty<string>();
        public string[] ExportValues { get; set; } = Array.Empty<string>();
        public IReadOnlyList<PdfFormFieldOption> ChoiceOptions { get; set; } = Array.Empty<PdfFormFieldOption>();
        public IReadOnlyList<int> SelectedIndices { get; set; } = Array.Empty<int>();
        public double ButtonSize { get; set; }
        public double ButtonGap { get; set; }
        public PdfFormFieldStyle Style { get; set; } = new PdfFormFieldStyle();
        public bool IsComboBox { get; set; }
        public bool AllowsMultipleSelection { get; set; }
        public int? StructureParentElementIndex { get; set; }
        public PageStructElement? StructureParentElement { get; set; }
        public System.Collections.Generic.List<RadioButtonWidgetAnnotation> RadioWidgets { get; } = new();
    }

    private static string ResolveChoiceAppearanceValue(FormFieldAnnotation field) {
        IReadOnlyList<string> selectedValues = field.Values.Count > 0 ? field.Values : new[] { field.Value };
        if (field.ChoiceOptions.Count == 0) return string.Join(", ", selectedValues);
        if (field.SelectedIndices.Count == selectedValues.Count && field.SelectedIndices.Count > 0) {
            return string.Join(", ", field.SelectedIndices.Select(index =>
                index >= 0 && index < field.ChoiceOptions.Count ? field.ChoiceOptions[index].DisplayText : selectedValues[0]));
        }
        return string.Join(", ", selectedValues.Select(value =>
            field.ChoiceOptions.FirstOrDefault(option => string.Equals(option.ExportValue, value, StringComparison.Ordinal))?.DisplayText ?? value));
    }

    private sealed class RadioButtonWidgetAnnotation {
        public PageStructElement? NavigationTarget { get; set; }
        public double X1 { get; set; }
        public double Y1 { get; set; }
        public double X2 { get; set; }
        public double Y2 { get; set; }
        /// <summary>Scale and clockwise turn of this button; buttons of one field can be transformed separately.</summary>
        public double AppearanceScale { get; set; } = 1D;
        public int Rotation { get; set; }
        public string Option { get; set; } = string.Empty;
        public PdfFormFieldStyle Style { get; set; } = new PdfFormFieldStyle();
        public int? StructureParentElementIndex { get; set; }
        public PageStructElement? StructureParentElement { get; set; }
    }

    private sealed class PositionedRadioButtonSerializationPlan {
        public int ParentFieldId { get; set; }
        public string Value { get; set; } = "Off";
        public PdfFormFieldStyle Style { get; set; } = new PdfFormFieldStyle();
        public System.Collections.Generic.List<string> Options { get; } = new();
        public System.Collections.Generic.List<string> ExportValues { get; } = new();
        public System.Collections.Generic.List<int> WidgetObjectIds { get; } = new();
    }

    private static System.Collections.Generic.Dictionary<string, string> ResolvePositionedRadioButtonValues(
        IEnumerable<FormFieldAnnotation> fields) {
        var values = new System.Collections.Generic.Dictionary<string, string>(StringComparer.Ordinal);
        foreach (FormFieldAnnotation field in fields) {
            if (field.Kind != FormFieldAnnotationKind.RadioButtonGroup || field.RadioWidgets.Count == 0) continue;
            if (!values.ContainsKey(field.Name)) values[field.Name] = "Off";
            if (!string.Equals(field.Value, "Off", StringComparison.Ordinal)) values[field.Name] = field.Value;
        }
        return values;
    }

    private sealed class AnnotationStructureReference {
        public int StructParentIndex { get; set; }
        public int StructElementIndex { get; set; }
        public int ObjectId { get; set; }
    }

    private enum FormFieldAnnotationKind {
        Text,
        CheckBox,
        Choice,
        RadioButtonGroup,
        Signature
    }

    private static void CoalescePositionedRadioButtonFields(System.Collections.Generic.List<FormFieldAnnotation> fields) {
        var groups = new System.Collections.Generic.Dictionary<string, FormFieldAnnotation>(StringComparer.Ordinal);
        for (int index = 0; index < fields.Count; index++) {
            FormFieldAnnotation candidate = fields[index];
            if (candidate.Kind != FormFieldAnnotationKind.RadioButtonGroup || candidate.RadioWidgets.Count == 0) continue;
            if (!groups.TryGetValue(candidate.Name, out FormFieldAnnotation? group)) {
                groups[candidate.Name] = candidate;
                continue;
            }

            ValidateCompatibleRadioFieldStyle(group.Style, candidate.Style, candidate.Name);
            if (group.Options.Intersect(candidate.Options, StringComparer.Ordinal).Any()) {
                throw new ArgumentException("Canvas radio button options must be unique within one field name.");
            }
            group.Options = group.Options.Concat(candidate.Options).ToArray();
            group.ExportValues = group.ExportValues.Concat(candidate.ExportValues).ToArray();
            group.RadioWidgets.AddRange(candidate.RadioWidgets);
            if (candidate.Style.IsRequired) group.Style.IsRequired = true;
            if (!string.Equals(candidate.Value, "Off", StringComparison.Ordinal)) group.Value = candidate.Value;
            group.X1 = Math.Min(group.X1, candidate.X1);
            group.Y1 = Math.Min(group.Y1, candidate.Y1);
            group.X2 = Math.Max(group.X2, candidate.X2);
            group.Y2 = Math.Max(group.Y2, candidate.Y2);
            fields.RemoveAt(index);
            index--;
        }
    }

    private static void ValidateCompatibleRadioFieldStyle(PdfFormFieldStyle established, PdfFormFieldStyle candidate, string fieldName) {
        if (established.IsReadOnly == candidate.IsReadOnly
            && established.IsNoExport == candidate.IsNoExport) {
            return;
        }

        throw new ArgumentException(
            "Canvas radio widgets sharing field name '" + fieldName + "' must use consistent read-only and no-export settings.");
    }

    private sealed class PageBookmark {
        public PageStructElement? StructureElement { get; set; }
        public string? StructureElementKey { get; set; }
        public double X { get; set; }
        public string? Uri { get; set; }
        public int Level { get; set; }
        public string Title { get; set; } = string.Empty;
        public double Y { get; set; }
        public PdfOutlineState OutlineState { get; set; }
        public int? DocumentOrder { get; set; }
        /// <summary>The page mark this entry belongs to, or null when the flow placed it.</summary>
        public int? PageMark { get; set; }
    }

    private sealed class PageNamedDestination {
        /// <summary>The page mark this target belongs to, or null when the flow placed it.</summary>
        public int? PageMark { get; set; }
        public PageStructElement? StructureElement { get; set; }
        public bool AttachToNextStructure { get; set; }
        public double X { get; set; }
        public string Name { get; set; } = string.Empty;
        public double Y { get; set; }
    }

    private sealed class PageSection {
        public string DestinationName { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public int Level { get; set; }
        public double Y { get; set; }
        public PdfSectionReference? Reference { get; set; }
    }

    private sealed class PageStructElement {
        // Source admission order survives deferred serialization and clipping.
        public PageStructElement? NextNavigationSource {
            get => _rare?.NextNavigationSource;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).NextNavigationSource = value; }
        }
        public bool NavigationSourceRemoved { get; set; }
        public PdfListNumbering? ListNumbering {
            get => _rare?.ListNumbering;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).ListNumbering = value; }
        }
        public string? StructureElementKey { get; set; }
        public string? Language {
            get => _rare?.Language;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).Language = value; }
        }
        public long? LogicalOrder { get; set; }
        public int? MarkedContentId { get; set; }
        public System.Collections.Generic.List<int>? AdditionalMarkedContentIds {
            get => _rare?.AdditionalMarkedContentIds;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).AdditionalMarkedContentIds = value; }
        }
        public PdfInlineEquation? EquationSource {
            get => _rare?.EquationSource;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).EquationSource = value; }
        }
        public string StructureType { get; set; } = "P";
        public string AlternativeText {
            get => _rare?.AlternativeText ?? string.Empty;
            set { if (_rare != null || value.Length != 0) (_rare ??= new RareValues()).AlternativeText = value; }
        }
        /// <summary>The text in reading order, for content whose glyphs are painted in another order.</summary>
        public string? ActualText {
            get => _rare?.ActualText;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).ActualText = value; }
        }
        public string TableHeaderScope {
            get => _rare?.TableHeaderScope ?? string.Empty;
            set { if (_rare != null || value.Length != 0) (_rare ??= new RareValues()).TableHeaderScope = value; }
        }
        public int TableColumnSpan { get; set; } = 1;
        public int TableRowSpan { get; set; } = 1;
        public int? ParentElementIndex { get; set; }
        public PageStructElement? ParentElement { get; set; }
        public bool IsLinkLeadingWhitespace { get; set; }
        public int? AnnotationObjectId {
            get => _rare?.AnnotationObjectId;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).AnnotationObjectId = value; }
        }
        public System.Collections.Generic.List<int>? AdditionalAnnotationObjectIds {
            get => _rare?.AdditionalAnnotationObjectIds;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).AdditionalAnnotationObjectIds = value; }
        }
        public int? AnnotationStructParentIndex {
            get => _rare?.AnnotationStructParentIndex;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).AnnotationStructParentIndex = value; }
        }
        public System.Collections.Generic.List<int>? AdditionalAnnotationStructParentIndexes {
            get => _rare?.AdditionalAnnotationStructParentIndexes;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).AdditionalAnnotationStructParentIndexes = value; }
        }
        public bool SpansPages { get; set; }
        // A canvas text Span carries no attributes of its own; as the only child of a text
        // container its content can belong to that container directly.
        public bool IsPlainCanvasTextSpan { get; set; }
        // A paragraph the source adapter generated for loose text in a table cell, not an authored paragraph.
        public bool IsAnonymousBlock { get; set; }
        public int ObjectId { get; set; }
        public IReadOnlyList<PdfEmbeddedFile> AssociatedFiles {
            get => _rare?.AssociatedFiles ?? Array.Empty<PdfEmbeddedFile>();
            set { if (_rare != null || value.Count != 0) (_rare ??= new RareValues()).AssociatedFiles = value; }
        }
        public IReadOnlyList<int> AssociatedFileIds {
            get => _rare?.AssociatedFileIds ?? Array.Empty<int>();
            set { if (_rare != null || value.Count != 0) (_rare ??= new RareValues()).AssociatedFileIds = value; }
        }

        // Set by LinkStructureTree while the tree is written.
        public LayoutResult.Page? TreePage { get; set; }
        public bool IsOnSeveralPages { get; set; }
        public PageStructElement? TreeParent { get; set; }
        public int TreeChildCount { get; set; }
        /// <summary>Elements that name this one as their parent object, in page and source order.</summary>
        public System.Collections.Generic.List<PageStructElement>? ReferencedChildren {
            get => _rare?.ReferencedChildren;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).ReferencedChildren = value; }
        }
        /// <summary>The rows, row groups and cells of a table part, in reading order.</summary>
        public System.Collections.Generic.List<PageStructElement>? TableChildren { get; set; }
        /// <summary>The identifiers of the header cells that apply to this table cell.</summary>
        public string[]? TableHeaderIds {
            get => _rare?.TableHeaderIds;
            set { if (_rare != null || value != null) (_rare ??= new RareValues()).TableHeaderIds = value; }
        }
        /// <summary>The parent that writes this merged leaf's marked content; null when the element writes its own object.</summary>
        public PageStructElement? MergedInto { get; set; }
        /// <summary>The merged leaf whose marked content this element writes.</summary>
        public PageStructElement? MergedContent { get; set; }

        // Few elements have any of these, and a tagged table has several elements for each cell.
        private RareValues? _rare;

        private sealed class RareValues {
            public PageStructElement? NextNavigationSource;
            public PdfListNumbering? ListNumbering;
            public string? Language;
            public System.Collections.Generic.List<int>? AdditionalMarkedContentIds;
            public PdfInlineEquation? EquationSource;
            public string? ActualText;
            public string AlternativeText = string.Empty;
            public string TableHeaderScope = string.Empty;
            public int? AnnotationObjectId;
            public System.Collections.Generic.List<int>? AdditionalAnnotationObjectIds;
            public int? AnnotationStructParentIndex;
            public System.Collections.Generic.List<int>? AdditionalAnnotationStructParentIndexes;
            public IReadOnlyList<PdfEmbeddedFile> AssociatedFiles = Array.Empty<PdfEmbeddedFile>();
            public IReadOnlyList<int> AssociatedFileIds = Array.Empty<int>();
            public System.Collections.Generic.List<PageStructElement>? ReferencedChildren;
            public string[]? TableHeaderIds;
        }
    }

    private sealed class PageNumberInfo {
        public int VariantPageNumber { get; }
        public int PageNumber { get; }
        public int TotalPages { get; }
        public int SectionPages { get; }

        public PageNumberInfo(int variantPageNumber, int pageNumber, int totalPages, int sectionPages) {
            VariantPageNumber = variantPageNumber;
            PageNumber = pageNumber;
            TotalPages = totalPages;
            SectionPages = sectionPages;
        }
    }

    private sealed class PageGraphicsState {
        public string Name { get; set; } = string.Empty;
        public double FillOpacity { get; set; } = 1D;
        public double StrokeOpacity { get; set; } = 1D;
        public OfficeBlendMode BlendMode { get; set; } = OfficeBlendMode.Normal;
    }

    private sealed class PageShading {
        public bool InterpolateAlphaSeparately { get; set; }
        public bool IsOpacityData { get; set; }
        public OfficeGradientColorInterpolation ColorInterpolation { get; set; }
        public string Name { get; set; } = string.Empty;
        public bool IsRadial { get; set; }
        public OfficeGradientSpreadMode SpreadMode { get; set; }
        public OfficeColor? OutsideColor { get; set; }
        public System.Collections.Generic.IReadOnlyList<OfficeGradientStop> Stops { get; set; } = System.Array.Empty<OfficeGradientStop>();
        public double X0 { get; set; }
        public double Y0 { get; set; }
        public double R0 { get; set; }
        public double X1 { get; set; }
        public double Y1 { get; set; }
        public double R1 { get; set; }
        public double AlphaLeft { get; set; } = double.PositiveInfinity;
        public double AlphaBottom { get; set; } = double.PositiveInfinity;
        public double AlphaRight { get; set; } = double.NegativeInfinity;
        public double AlphaTop { get; set; } = double.NegativeInfinity;

        public bool MatchesAxial(double x0, double y0, double x1, double y1, System.Collections.Generic.IReadOnlyList<OfficeGradientStop> stops) =>
            !IsRadial && MatchesCoordinatesAndStops(x0, y0, 0D, x1, y1, 0D, stops);

        public bool MatchesRadial(double x0, double y0, double r0, double x1, double y1, double r1, System.Collections.Generic.IReadOnlyList<OfficeGradientStop> stops, OfficeColor? outsideColor) =>
            IsRadial && OutsideColor == outsideColor && MatchesCoordinatesAndStops(x0, y0, r0, x1, y1, r1, stops);

        private bool MatchesCoordinatesAndStops(double x0, double y0, double r0, double x1, double y1, double r1, System.Collections.Generic.IReadOnlyList<OfficeGradientStop> stops) {
            if (!X0.Equals(x0) || !Y0.Equals(y0) || !R0.Equals(r0) || !X1.Equals(x1) || !Y1.Equals(y1) || !R1.Equals(r1) || Stops.Count != stops.Count) {
                return false;
            }

            for (int index = 0; index < Stops.Count; index++) {
                if (!Stops[index].Equals(stops[index])) return false;
            }

            return true;
        }
    }

    private sealed class PageEffectGroup {
        public PageTilingPattern? TilingPattern { get; set; }
        public PdfPageContentHandle Content { get; set; }
        /// <summary>An earlier group of the page with the same content, whose Form this group draws.</summary>
        public PageEffectGroup? SharedForm { get; set; }
        public PageEffectGroup? SoftMask { get; set; }
        public OfficeSoftMaskMode SoftMaskMode { get; set; }
        public bool IsOpacityData { get; set; }
        public string? MaskGraphicsStateName { get; set; }
        public string Token { get; set; } = string.Empty;
        public OfficeTransform Transform { get; set; } = OfficeTransform.Identity;
        public string? GraphicsStateName { get; set; }
        public string Name { get; set; } = string.Empty;
        public int ObjectId { get; set; }
        public double BoundsLeft { get; set; }
        public double BoundsBottom { get; set; }
        public double BoundsRight { get; set; }
        public double BoundsTop { get; set; }
        public int? StructParentIndex { get; set; }
        public System.Collections.Generic.List<int> MarkedContentIds { get; } = new();
    }

    private sealed class OutlineNode {
        public PageStructElement? StructureElement { get; set; }
        public string? StructureElementKey { get; set; }
        public double X { get; set; }
        public string? Uri { get; set; }
        public int Id { get; set; }
        public int Level { get; set; }
        public int PageIndex { get; set; }
        public double Y { get; set; }
        public string Title { get; set; } = string.Empty;
        public PdfOutlineState OutlineState { get; set; }
        public OutlineNode? Parent { get; set; }
        public int SiblingIndex { get; set; }
        public System.Collections.Generic.List<OutlineNode> Children { get; } = new();
    }

    private sealed class PageImage {
        public PageStructElement? NavigationTarget { get; set; }
        public OfficeImageOrientation Orientation { get; set; } = OfficeImageOrientation.Normal;
        public bool IsOpacityData { get; set; }
        public bool Interpolate { get; set; }
        private byte[]? _data;
        /// <summary>The block this image is placed from, whose bytes stand until the page has its own.</summary>
        public ImageBlock? Source { get; init; }
        public byte[] Data { get => _data ?? Source?.Data ?? System.Array.Empty<byte>(); set => _data = value; }
        public OfficeImageInfo Info { get; set; } = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        public PdfImageStream? PreparedStream { get; set; }
        /// <summary>The parsed drawing of an SVG image that is drawn as vectors.</summary>
        public OfficeDrawing? SvgDrawing { get; set; }
        /// <summary>The shared Form XObject that draws this SVG image.</summary>
        public SvgFormXObject? SvgForm { get; set; }
        /// <summary>Vector content for an SVG image that cannot use a shared Form, in drawing units with a y-up origin.</summary>
        public string? SvgContent { get; set; }
        /// <summary>Images of the page that <see cref="SvgContent"/> draws in its own units.</summary>
        public List<PageImage>? SvgImages { get; set; }
        /// <summary>Points on the page per unit of <see cref="W"/> and <see cref="H"/>, for an image drawn inside <see cref="SvgContent"/>.</summary>
        public double? PlacementScale { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double W { get; set; }
        public double H { get; set; }
        public double? EffectiveX { get; set; }
        public double? EffectiveY { get; set; }
        public double? EffectiveW { get; set; }
        public double? EffectiveH { get; set; }
        public OfficeClipPath? ClipPath { get; set; }
        public double ClipX { get; set; }
        public double ClipY { get; set; }
        public double ClipHeight { get; set; }
        public OfficeImageSourceCrop SourceCrop { get; set; }
        public PdfImageOutline? Outline { get; init; }
        public bool ShadowNeedsOpaquePicture { get; init; }
        /// <summary>When set, maps the image's unit square directly, such as a PNG glyph through its text matrix.</summary>
        public OfficeTransform? UnitSquareTransform { get; set; }
        public bool IsBackgroundDecoration { get; set; }
        public bool IsInlineDecoration { get; set; }
        public bool IsDecorativeArtifact => IsBackgroundDecoration || IsInlineDecoration;
        public double Opacity { get; set; } = 1D;
        /// <summary>Opacity mixed into the pixels because the output standard has no transparency.</summary>
        public double FlattenedOpacity { get; set; } = 1D;
        public double RotationAngle { get; set; }
        public double? RotationCenterX { get; set; }
        public double? RotationCenterY { get; set; }
        public bool HorizontalFlip { get; set; }
        public bool VerticalFlip { get; set; }
        public string? GraphicsStateName { get; set; }
        public string? AlternativeText { get; set; }
        /// <summary>Set for an equation drawing: the text extraction returns in place of its glyphs.</summary>
        public string? EquationText { get; set; }
        /// <summary>Content that writes the characters the drawing stands for as invisible text.</summary>
        public string? SearchableTextContent { get; set; }
        public long? LogicalOrder { get; set; }
        public bool SuppressAccessibilityWrapper { get; set; }
        public int? StructureParentElementIndex { get; set; }
        public PageStructElement? StructureParentElement { get; set; }
        public int? MarkedContentId { get; set; }
        public int? StructElementIndex { get; set; }
        public string? InlineDrawToken { get; set; }
        public bool IsForeground { get; set; }
        public OfficeTransform ForegroundTransform { get; set; } = OfficeTransform.Identity;
        public uint ForegroundZOrder { get; set; }
        public bool DebugBox { get; set; }
        public string Name { get; set; } = string.Empty;
        public int ObjectId { get; set; }
    }
}
