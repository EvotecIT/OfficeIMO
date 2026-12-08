using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Provenance;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Inspects DOCX-family content that remains machine-readable while hidden or outside the primary document story.</summary>
    internal static OfficeContentSafetyReport InspectContentSafety(
        string filePath,
        OfficeContentSafetyOptions? options = null) => InspectContentSafety(filePath, options, CancellationToken.None);

    /// <summary>Inspects a saved Word package with cancellation during bounded input reading and text traversal.</summary>
    internal static OfficeContentSafetyReport InspectContentSafety(
        string filePath, OfficeContentSafetyOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        return InspectContentSafety(OfficeContentSafetyInputGuard.ReadAllBytes(filePath, effective, inspectZipPackage: true, cancellationToken), effective, cancellationToken);
    }

    /// <summary>Inspects encoded DOCX, DOCM, DOTX, or DOTM bytes.</summary>
    internal static OfficeContentSafetyReport InspectContentSafety(
        byte[] documentBytes,
        OfficeContentSafetyOptions? options = null) => InspectContentSafety(documentBytes, options, CancellationToken.None);

    /// <summary>Inspects encoded Word content while observing cancellation between native text surfaces.</summary>
    internal static OfficeContentSafetyReport InspectContentSafety(
        byte[] documentBytes, OfficeContentSafetyOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(documentBytes);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        OfficeContentSafetyInputGuard.ValidateBytes(documentBytes, effective, inspectZipPackage: true);
        using var stream = new MemoryStream(documentBytes, writable: false);
        using OfficeOpcPackage relationships = OfficeOpcPackage.Open(stream, leaveOpen: true);
        stream.Position = 0;
        using OfficeOpcEditablePackage document = OfficeOpcEditablePackage.Open(stream, leaveOpen: true, poolTrees: true);
        return InspectContentSafetyDocument(document, relationships, effective, targets: null, cancellationToken);
    }

    /// <summary>Removes exact selected concealed-content findings and reinspects the encoded document.</summary>
    public static OfficeContentCleanupResult RemoveSelectedContent(
        byte[] documentBytes,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null) {
        ArgumentNullException.ThrowIfNull(documentBytes);
        ArgumentNullException.ThrowIfNull(selection);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        OfficeContentSafetyReport before = InspectContentSafety(documentBytes, options.Inspection);
        IReadOnlyList<OfficeContentSafetyFinding> selected = OfficeContentSafetyBuilder.ResolveSelection(before, selection);
        if (selected.Count == 0) return new OfficeContentCleanupResult((byte[])documentBytes.Clone(), before, before, Array.Empty<OfficeContentCleanupChange>());

        byte[] mutableBytes = PrepareContentSafetyMutation(documentBytes, options);
        using var stream = new MemoryStream(mutableBytes, writable: false);
        using OfficeOpcPackage relationships = OfficeOpcPackage.Open(stream, leaveOpen: true);
        stream.Position = 0;
        using OfficeOpcEditablePackage document = OfficeOpcEditablePackage.Open(stream, leaveOpen: true, poolTrees: true);
        var targets = new Dictionary<string, WordCleanupTarget>(StringComparer.Ordinal);
        OfficeContentSafetyReport current = InspectContentSafetyDocument(document, relationships, options.Inspection, targets);
        IReadOnlyList<OfficeContentSafetyFinding> currentSelection = OfficeContentSafetyBuilder.ResolveSelection(current, selection);
        foreach (IGrouping<WordCleanupTarget, OfficeContentSafetyFinding> group in currentSelection
            .OrderByDescending(item => item.SourceTextOffset ?? -1)
            .GroupBy(item => targets[item.Id])) {
            group.Key.Remove();
        }

        using var destination = new MemoryStream();
        document.Save(destination);
        byte[] output = destination.ToArray();
        OfficeContentSafetyReport after = InspectContentSafety(output, options.Inspection);
        OfficeContentCleanupChange[] changes = selected.Select(item => new OfficeContentCleanupChange(item.Id, item.Location, item.CleanupCapability)).ToArray();
        return new OfficeContentCleanupResult(output, before, after, changes);
    }

    /// <summary>Atomically writes an explicitly cleaned DOCX-family artifact.</summary>
    public static OfficeContentCleanupResult RemoveSelectedContent(
        string inputPath,
        string outputPath,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        OfficeContentCleanupResult result = RemoveSelectedContent(OfficeContentSafetyInputGuard.ReadAllBytes(inputPath, options.Inspection, inspectZipPackage: true), selection, options);
        OfficeFileCommit.WriteAllBytes(outputPath, result.Output);
        return result;
    }

    private static OfficeContentSafetyReport InspectContentSafetyDocument(
        OfficeOpcEditablePackage document,
        OfficeOpcPackage relationships,
        OfficeContentSafetyOptions? options,
        IDictionary<string, WordCleanupTarget>? targets, CancellationToken cancellationToken = default) {
        string main = relationships.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
            ?? throw new InvalidDataException("The package has no Word main document part.");
        return InspectContentSafetyDocument(ReadContentSafetyRoot(document, main, "document"), ReadRelatedRoots,
            options, targets, cancellationToken);

        IEnumerable<OfficeXmlNode> ReadRelatedRoots(string type, string rootName) {
            foreach (OfficeOpcRelationship relationship in relationships.GetRelationships(main)) {
                if (relationship.Type != type) continue;
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode root = ReadContentSafetyRoot(document, relationship.TargetPartName, rootName);
                if (root.Exists) yield return root;
            }
        }
    }

    private static OfficeContentSafetyReport InspectContentSafetyDocument(
        OfficeXmlNode mainDocument,
        Func<string, string, IEnumerable<OfficeXmlNode>> readRelatedRoots,
        OfficeContentSafetyOptions? options,
        IDictionary<string, WordCleanupTarget>? targets, CancellationToken cancellationToken) {
        if (mainDocument.IsNone) throw new InvalidDataException("The Word main document part has no document root.");

        var builder = new OfficeContentSafetyBuilder("Word Open XML", options, cancellationToken);
        OfficeXmlNode styles = builder.Options.TextIntegrityOnly ? default :
            readRelatedRoots(WordPackageView.StylesRelationshipType, "styles").FirstOrDefault();
        WordStyleResolver? styleResolver = builder.Options.TextIntegrityOnly ? null : new WordStyleResolver(styles);
        var primaryStories = new List<OfficeXmlNode> { mainDocument };
        InspectWordRoot(mainDocument, "Document", false, styleResolver, builder, targets);
        InspectRepeatingStories(WordPackageView.HeaderRelationshipType, "hdr", "Header");
        InspectRepeatingStories(WordPackageView.FooterRelationshipType, "ftr", "Footer");
        InspectSingleStory(WordPackageView.FootnotesRelationshipType, "footnotes", "Footnotes");
        InspectSingleStory(WordPackageView.EndnotesRelationshipType, "endnotes", "Endnotes");
        InspectSingleStory(WordPackageView.CommentsRelationshipType, "comments", "Comments");
        InspectWordAlternativeText(primaryStories, builder, targets);
        cancellationToken.ThrowIfCancellationRequested();
        return builder.Build();

        void InspectRepeatingStories(string type, string rootName, string label) {
            int index = 0;
            foreach (OfficeXmlNode root in readRelatedRoots(type, rootName)) {
                cancellationToken.ThrowIfCancellationRequested();
                primaryStories.Add(root);
                InspectWordRoot(root, label + "[" + (++index).ToString(CultureInfo.InvariantCulture) + "]", false, styleResolver, builder, targets);
            }
        }

        void InspectSingleStory(string type, string rootName, string label) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode root = readRelatedRoots(type, rootName).FirstOrDefault();
            if (root.Exists) InspectWordRoot(root, label, true, styleResolver, builder, targets);
        }
    }

    private static OfficeXmlNode ReadContentSafetyRoot(OfficeOpcEditablePackage document, string? part, string rootName) {
        if (part == null || !document.PartExists(part)) return default;
        OfficeXmlTree tree = document.GetXml(part);
        return tree.IsElement(tree.Root, WordXml.W, rootName) ? new OfficeXmlNode(tree, tree.Root) : default;
    }

    private static void InspectWordRoot(
        OfficeXmlNode root,
        string rootLocation,
        bool nonPrimary,
        WordStyleResolver? styleResolver,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, WordCleanupTarget>? targets) {
        int runIndex = 0;
        foreach (OfficeXmlNode run in WordStoryContent.Descendants(root)) {
            if (!run.Is(WordXml.W, "r")) continue;
            builder.CancellationToken.ThrowIfCancellationRequested();
            string text = string.Concat(WordStoryContent.Descendants(run)
                .Where(WordStoryContent.IsText).Select(node => node.InnerText));
            if (text.Length == 0) continue;
            string location = rootLocation + "/Run[" + (++runIndex).ToString(CultureInfo.InvariantCulture) + "]";
            OfficeContentConcealmentKind? kind = null;
            string? evidence = null;
            if (!builder.Options.TextIntegrityOnly) {
                EffectiveWordRunStyle style = styleResolver!.Resolve(run);
                if (style.Hidden) {
                    kind = OfficeContentConcealmentKind.HiddenByProperty;
                    evidence = "The effective Word run formatting enables vanish, webHidden, or specVanish.";
                } else if (run.Ancestor(WordXml.W, "del").Exists) {
                    kind = OfficeContentConcealmentKind.HiddenByProperty;
                    evidence = "The run is retained as deleted revision content and is not ordinary current text.";
                } else if (style.FontSizePoints.HasValue && style.FontSizePoints.Value <= builder.Options.MaximumTinyFontSize.ToPoints()) {
                    kind = OfficeContentConcealmentKind.TinyText;
                    evidence = "The effective Word font size is " + style.FontSizePoints.Value.ToString("0.###", CultureInfo.InvariantCulture) + "pt.";
                } else if (HasZeroDrawingExtent(run)) {
                    kind = OfficeContentConcealmentKind.ZeroDimension;
                    evidence = "The owning Word drawing or VML shape has zero visible geometry.";
                } else if (TryGetWordContrast(style, out double contrast, out string colors) && contrast < builder.Options.MinimumVisibleContrastRatio) {
                    kind = OfficeContentConcealmentKind.LowContrastText;
                    evidence = colors + " has contrast ratio " + contrast.ToString("0.###", CultureInfo.InvariantCulture) + ".";
                } else if (nonPrimary && builder.Options.IncludeNonPrimaryContent) {
                    kind = OfficeContentConcealmentKind.NonPrimaryContent;
                    evidence = "The text is stored outside the primary body story in " + rootLocation + ".";
                }
            }
            if (kind.HasValue) {
                OfficeContentSafetyFinding finding = builder.Add(
                    kind.Value,
                    OfficeContentSafetyRisk.ContextDependent,
                    location,
                    evidence!,
                    text,
                    OfficeContentCleanupCapability.RemoveElement,
                    inspectTextIntegrityEvidence: false);
                if (targets != null) targets[finding.Id] = WordCleanupTarget.ForElement(run);
            }
            int textIndex = 0;
            foreach (OfficeXmlNode textNode in WordStoryContent.Descendants(run)) {
                if (!textNode.Is(WordXml.W, "t")) continue;
                string nodeText = textNode.InnerText;
                if (nodeText.Length == 0) continue;
                string nodeLocation = location + "/Text[" + (++textIndex).ToString(CultureInfo.InvariantCulture) + "]";
                IReadOnlyList<OfficeContentSafetyFinding> unicode = kind.HasValue
                    ? builder.InspectChargedTextIntegrity(nodeLocation, nodeText, OfficeContentCleanupCapability.RemoveText)
                    : builder.InspectVisibleText(nodeLocation, nodeText, OfficeContentCleanupCapability.RemoveText);
                if (targets != null) foreach (OfficeContentSafetyFinding item in unicode) targets[item.Id] = WordCleanupTarget.ForTextRange(textNode, item);
            }
        }
    }

    private static void InspectWordAlternativeText(
        IEnumerable<OfficeXmlNode> roots,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, WordCleanupTarget>? targets) {
        if (!builder.Options.IncludeNonPrimaryContent) return;
        int index = 0;
        foreach (OfficeXmlNode properties in roots.SelectMany(root => WordStoryContent.Descendants(root))) {
            if (!properties.Is(WordXml.Wp, "docPr")) continue;
            builder.CancellationToken.ThrowIfCancellationRequested();
            index++;
            AddAlternativeText(properties, properties.Attribute("descr"), "description", "Description", index, builder, targets);
            AddAlternativeText(properties, properties.Attribute("title"), "title", "Title", index, builder, targets);
        }
    }

    private static void AddAlternativeText(
        OfficeXmlNode properties,
        string? value,
        string attributeName,
        string displayName,
        int index,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, WordCleanupTarget>? targets) {
        if (string.IsNullOrEmpty(value)) return;
        string location = "DrawingProperties[" + index.ToString(CultureInfo.InvariantCulture) + "]/@" + attributeName;
        if (builder.Options.TextIntegrityOnly) {
            builder.InspectVisibleText(location, value);
            return;
        }
        OfficeContentSafetyFinding finding = builder.Add(
            OfficeContentConcealmentKind.NonPrimaryContent,
            OfficeContentSafetyRisk.Informational,
            location,
            "Drawing " + displayName + " alternative text is machine-readable but not ordinary body text.",
            value,
            OfficeContentCleanupCapability.RemoveText);
        if (targets != null) targets[finding.Id] = WordCleanupTarget.ForAttribute(properties, attributeName);
    }

    private static bool HasZeroDrawingExtent(OfficeXmlNode run) {
        foreach (OfficeXmlNode drawing in WordStoryContent.Descendants(run)) {
            if (!drawing.Is(WordXml.W, "drawing")) continue;
            OfficeXmlNode extent = WordStoryContent.Descendants(drawing)
                .FirstOrDefault(node => node.Is(WordXml.Wp, "extent"));
            if (extent.Int64Attribute("cx") <= 0 || extent.Int64Attribute("cy") <= 0) return true;
        }
        for (OfficeXmlNode ancestor = run.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
            if (!string.Equals(ancestor.LocalName, "shape", StringComparison.OrdinalIgnoreCase)) continue;
            string style = ancestor.Attribute("style") ?? string.Empty;
            string compact = style.Replace(" ", string.Empty).ToLowerInvariant();
            if (compact.Contains("width:0") || compact.Contains("height:0")) return true;
        }
        return false;
    }

    private static bool TryGetWordContrast(EffectiveWordRunStyle style, out double ratio, out string evidence) {
        ratio = 0;
        evidence = string.Empty;
        if (!TryParseWordColor(style.Foreground, out OfficeColor foreground)) return false;
        OfficeColor background = TryParseWordColor(style.Background, out OfficeColor parsedBackground) ? parsedBackground : OfficeColor.White;
        ratio = OfficeColorContrast.ContrastRatio(foreground, background);
        evidence = "Effective Word foreground #" + foreground.ToRgbHex() + " against background #" + background.ToRgbHex();
        return true;
    }

    private static bool TryParseWordColor(string? value, out OfficeColor color) {
        string normalized = value?.Trim() ?? string.Empty;
        if (normalized.Length == 6 && OfficeColor.TryParse(normalized, OfficeColorSyntax.Hex, out color)) return true;
        color = default;
        return false;
    }

    private static byte[] PrepareContentSafetyMutation(byte[] data, OfficeContentCleanupOptions cleanupOptions) {
        OfficeSignatureMutationPolicy signaturePolicy = cleanupOptions.SignatureMutationPolicy;
        OfficeProvenanceRemovalOptions provenanceOptions =
            OfficeContentSafetyProvenanceOptions.CreateSignatureRemovalOptions(cleanupOptions);
        bool hasSignatures = HasPackageSignatures(data, provenanceOptions);
        if (!hasSignatures) return (byte[])data.Clone();
        if (signaturePolicy == OfficeSignatureMutationPolicy.BlockSave) {
            throw new InvalidOperationException("Content cleanup would invalidate existing Word package signatures. Select RemoveInvalidatedSignatures or PreserveSignatureMarkup explicitly.");
        }
        return signaturePolicy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
            ? StripPackageSignatures(data, provenanceOptions).Data
            : (byte[])data.Clone();
    }

    private sealed class WordStyleResolver {
        private const int MaxStyleChainDepth = 256;
        private readonly Dictionary<string, OfficeXmlNode> _styles;
        private readonly Dictionary<string, OfficeXmlNode[]> _styleChains = new(StringComparer.Ordinal);
        private readonly OfficeXmlNode _defaults;

        internal WordStyleResolver(OfficeXmlNode styles) {
            _styles = styles.WElements("style")
                .Where(style => style.WAttr("styleId") != null)
                .ToDictionary(style => style.WAttr("styleId")!, StringComparer.Ordinal);
            _defaults = styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr");
        }

        internal EffectiveWordRunStyle Resolve(OfficeXmlNode run) {
            var result = new EffectiveWordRunStyle();
            Apply(result, _defaults);
            OfficeXmlNode paragraph = run.Ancestor(WordXml.W, "p").WChild("pPr");
            OfficeXmlNode runProperties = run.WChild("rPr");
            ApplyStyleChain(result, paragraph.WChild("pStyle").WVal());
            ApplyStyleChain(result, runProperties.WChild("rStyle").WVal());
            Apply(result, paragraph.WChild("rPr"));
            Apply(result, runProperties);

            string? paragraphFill = paragraph.WChild("shd").WAttr("fill");
            if (!string.IsNullOrWhiteSpace(paragraphFill) && string.IsNullOrWhiteSpace(result.Background)) result.Background = paragraphFill;
            string? cellFill = run.Ancestor(WordXml.W, "tc").WChild("tcPr").WChild("shd").WAttr("fill");
            if (!string.IsNullOrWhiteSpace(cellFill) && string.IsNullOrWhiteSpace(result.Background)) result.Background = cellFill;
            return result;
        }

        private void ApplyStyleChain(EffectiveWordRunStyle target, string? styleId) {
            if (string.IsNullOrWhiteSpace(styleId)) return;
            if (!_styleChains.TryGetValue(styleId!, out OfficeXmlNode[]? chain)) {
                var inherited = new List<OfficeXmlNode>();
                var visited = new HashSet<string>(StringComparer.Ordinal);
                string? current = styleId;
                while (!string.IsNullOrWhiteSpace(current) && visited.Add(current!) && _styles.TryGetValue(current!, out OfficeXmlNode style)) {
                    if (inherited.Count == MaxStyleChainDepth) throw new InvalidDataException("The Word style inheritance chain exceeds the supported depth.");
                    inherited.Add(style);
                    current = style.WChild("basedOn").WVal();
                }
                inherited.Reverse();
                chain = inherited.ToArray();
                _styleChains.Add(styleId!, chain);
            }
            foreach (OfficeXmlNode style in chain) Apply(target, style.WChild("rPr"));
        }

        private static void Apply(EffectiveWordRunStyle target, OfficeXmlNode properties) {
            if (properties.IsNone) return;
            target.Vanish = ReadRunToggle(properties, "vanish") ?? target.Vanish;
            target.WebHidden = ReadRunToggle(properties, "webHidden") ?? target.WebHidden;
            target.SpecVanish = ReadRunToggle(properties, "specVanish") ?? target.SpecVanish;
            target.Bold = ReadRunToggle(properties, "b") ?? target.Bold;
            if (OfficeRoundTripText.TryParse(properties.WChild("sz").WVal(), NumberStyles.Float, CultureInfo.InvariantCulture, out double halfPoints)) {
                target.FontSizePoints = halfPoints / 2D;
            }
            string? foreground = properties.WChild("color").WVal();
            if (!string.IsNullOrWhiteSpace(foreground) && !string.Equals(foreground, "auto", StringComparison.OrdinalIgnoreCase)) target.Foreground = foreground;
            string? background = properties.WChild("shd").WAttr("fill");
            if (!string.IsNullOrWhiteSpace(background) && !string.Equals(background, "auto", StringComparison.OrdinalIgnoreCase)) target.Background = background;
        }

        private static bool? ReadRunToggle(OfficeXmlNode properties, string name) {
            OfficeXmlNode child = properties.WChild(name);
            return child.Exists ? WordXml.ParseOnOff(child.WVal()) ?? true : null;
        }
    }

    private sealed class EffectiveWordRunStyle {
        internal bool Vanish { get; set; }
        internal bool WebHidden { get; set; }
        internal bool SpecVanish { get; set; }
        internal bool Hidden => Vanish || WebHidden || SpecVanish;
        internal bool Bold { get; set; }
        internal double? FontSizePoints { get; set; }
        internal string? Foreground { get; set; }
        internal string? Background { get; set; }
    }

    private sealed class WordCleanupTarget : IEquatable<WordCleanupTarget> {
        private readonly OfficeXmlNode _element;
        private readonly string? _attribute;
        private readonly int? _offset;
        private readonly int? _length;
        private readonly string? _expected;
        private WordCleanupTarget(OfficeXmlNode element, string? attribute, int? offset = null, int? length = null, string? expected = null) { _element = element; _attribute = attribute; _offset = offset; _length = length; _expected = expected; }
        internal static WordCleanupTarget ForElement(OfficeXmlNode element) => new WordCleanupTarget(element, null);
        internal static WordCleanupTarget ForAttribute(OfficeXmlNode element, string attribute) => new WordCleanupTarget(element, attribute);
        internal static WordCleanupTarget ForTextRange(OfficeXmlNode text, OfficeContentSafetyFinding finding) => new WordCleanupTarget(
            text, null, finding.SourceTextOffset, finding.SourceTextLength,
            text.InnerText.Substring(finding.SourceTextOffset!.Value, finding.SourceTextLength!.Value));
        internal void Remove() {
            if (_offset.HasValue && _length.HasValue) {
                string current = _element.InnerText;
                if (_offset.Value > current.Length - _length.Value || !string.Equals(current.Substring(_offset.Value, _length.Value), _expected, StringComparison.Ordinal)) {
                    throw new InvalidOperationException("The selected Unicode text range no longer matches the inspected Word text node.");
                }
                _element.SetInnerText(current.Remove(_offset.Value, _length.Value));
                return;
            }
            if (_attribute != null) {
                _element.RemoveAttribute(_attribute == "description" ? "descr" : _attribute);
                return;
            }
            if (!WordStoryContent.HasOpaqueMarkup(_element)) {
                _element.Remove();
                return;
            }

            // The selection covers the exposed text of this run. Keep its extension and compatibility markup.
            foreach (OfficeXmlNode text in WordStoryContent.Descendants(_element).Where(WordStoryContent.IsText).ToArray()) {
                text.SetInnerText(string.Empty);
            }
        }
        public bool Equals(WordCleanupTarget? other) => other != null && _element == other._element && string.Equals(_attribute, other._attribute, StringComparison.Ordinal) && _offset == other._offset && _length == other._length;
        public override bool Equals(object? obj) => Equals(obj as WordCleanupTarget);
        public override int GetHashCode() { unchecked { return (_element.GetHashCode() * 397) ^ (_attribute?.GetHashCode() ?? 0) ^ (_offset ?? 0); } }
    }
}
