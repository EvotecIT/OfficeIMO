using System.Globalization;
using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private const int SafetyDrawing = OfficeXmlNamespaces.DrawingML;
    private const int SafetyPresentation = OfficeXmlNamespaces.PresentationML;

    /// <summary>Inspects PPTX, PPTM, and legacy PPT-family presentations through the normal first-party loader.</summary>
    internal static OfficeContentSafetyReport InspectContentSafety(
        string filePath,
        OfficeContentSafetyOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        return InspectContentSafety(OfficeContentSafetyInputGuard.ReadAllBytes(filePath, effective, inspectZipPackage: true), Path.GetFileName(filePath), effective);
    }

    /// <summary>Inspects encoded presentation bytes. The file name preserves macro and legacy-family routing.</summary>
    internal static OfficeContentSafetyReport InspectContentSafety(
        byte[] presentationBytes,
        string fileName = "presentation.pptx",
        OfficeContentSafetyOptions? options = null) {
        ArgumentNullException.ThrowIfNull(presentationBytes);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        OfficeContentSafetyInputGuard.ValidateBytes(presentationBytes, effective, inspectZipPackage: true);
        using PowerPointDocument presentation = LoadContentSafetyDocument(presentationBytes, fileName, readOnly: true);
        return InspectContentSafetyDocument(presentation, effective, targets: null);
    }

    /// <summary>Removes exact selected concealed-content findings and emits the same physical PowerPoint format.</summary>
    public static OfficeContentCleanupResult RemoveSelectedContent(
        byte[] presentationBytes,
        OfficeContentCleanupSelection selection,
        string fileName = "presentation.pptx",
        OfficeContentCleanupOptions? options = null) {
        ArgumentNullException.ThrowIfNull(presentationBytes);
        ArgumentNullException.ThrowIfNull(selection);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        OfficeContentSafetyReport before = InspectContentSafety(presentationBytes, fileName, options.Inspection);
        IReadOnlyList<OfficeContentSafetyFinding> selected = OfficeContentSafetyBuilder.ResolveSelection(before, selection);
        if (selected.Count == 0) return new OfficeContentCleanupResult((byte[])presentationBytes.Clone(), before, before, Array.Empty<OfficeContentCleanupChange>());

        using PowerPointDocument presentation = LoadContentSafetyDocument(presentationBytes, fileName, readOnly: false);
        var targets = new Dictionary<string, PowerPointCleanupTarget>(StringComparer.Ordinal);
        OfficeContentSafetyReport current = InspectContentSafetyDocument(presentation, options.Inspection, targets);
        IReadOnlyList<OfficeContentSafetyFinding> currentSelection = OfficeContentSafetyBuilder.ResolveSelection(current, selection);
        foreach (IGrouping<PowerPointCleanupTarget, OfficeContentSafetyFinding> group in currentSelection
            .OrderByDescending(item => item.SourceTextOffset ?? -1)
            .GroupBy(item => targets[item.Id])) group.Key.Remove();

        byte[] output = presentation.EncodeBytes(presentation.SourceFormat,
            new PowerPointSaveOptions { SignatureMutationPolicy = options.SignatureMutationPolicy });
        OfficeContentSafetyReport after = InspectContentSafety(output, fileName, options.Inspection);
        OfficeContentCleanupChange[] changes = selected.Select(item => new OfficeContentCleanupChange(item.Id, item.Location, item.CleanupCapability)).ToArray();
        return new OfficeContentCleanupResult(output, before, after, changes);
    }

    /// <summary>Atomically writes an explicitly cleaned PowerPoint artifact.</summary>
    public static OfficeContentCleanupResult RemoveSelectedContent(
        string inputPath,
        string outputPath,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        OfficeContentCleanupResult result = RemoveSelectedContent(OfficeContentSafetyInputGuard.ReadAllBytes(inputPath, options.Inspection, inspectZipPackage: true), selection, Path.GetFileName(inputPath), options);
        OfficeFileCommit.WriteAllBytes(outputPath, result.Output);
        return result;
    }

    private static PowerPointDocument LoadContentSafetyDocument(byte[] bytes, string fileName, bool readOnly) =>
        LoadDocument(bytes, fileName, sourceStream: null, new PowerPointLoadOptions {
            AccessMode = readOnly ? DocumentAccessMode.ReadOnly : DocumentAccessMode.ReadWrite,
            PersistenceMode = DocumentPersistenceMode.Explicit
        }, CancellationToken.None);

    private static OfficeContentSafetyReport InspectContentSafetyDocument(
        PowerPointDocument presentation,
        OfficeContentSafetyOptions? options,
        IDictionary<string, PowerPointCleanupTarget>? targets, CancellationToken cancellationToken = default) {
        var builder = new OfficeContentSafetyBuilder("PowerPoint " + presentation.SourceFormat, options, cancellationToken);
        long slideWidth = presentation.SlideSize.Width.ToEmus();
        long slideHeight = presentation.SlideSize.Height.ToEmus();
        for (int slideIndex = 0; slideIndex < presentation.Slides.Count; slideIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PowerPointSlide slide = presentation.Slides[slideIndex];
            InspectPowerPointSlide(slide, slideIndex + 1, slideWidth, slideHeight, builder, targets);
        }
        if (presentation.SourceFormat is PowerPointFileFormat.Ppt or PowerPointFileFormat.Pot or PowerPointFileFormat.Pps) {
            foreach (string diagnostic in presentation.LegacyPptImportDiagnostics.Select(item => item.ToString())) builder.AddDiagnostic(diagnostic);
        }
        builder.AddDiagnostic("PowerPoint color and font findings evaluate explicit run, shape, and resolved slide-background values. Conditional animation states and every master-list-style precedence combination are retained but not simulated as a timed slide show.");
        return builder.Build();
    }

    private static void InspectPowerPointSlide(
        PowerPointSlide slide,
        int slideNumber,
        long slideWidth,
        long slideHeight,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, PowerPointCleanupTarget>? targets) {
        PowerPointPartRef part = slide.PartRef;
        OfficeXmlNode root = part.Root;
        if (root.IsNone) throw new InvalidDataException("A slide part has no slide root.");
        string slideLocation = "Slide[" + slideNumber.ToString(CultureInfo.InvariantCulture) + "]";
        string slideText = string.Concat(root.ContentDescendants(SafetyDrawing, "t").Select(item => item.InnerText));
        if (slide.Hidden && !string.IsNullOrWhiteSpace(slideText)) {
            int shapeIndex = 0;
            foreach (PowerPointShape shape in slide.Shapes) {
                string text = string.Concat(shape.XmlElement.ContentDescendants(SafetyDrawing, "t").Select(item => item.InnerText));
                if (string.IsNullOrWhiteSpace(text)) continue;
                OfficeContentCleanupCapability capability = shape is PowerPointTextBox
                    ? OfficeContentCleanupCapability.RemoveText
                    : OfficeContentCleanupCapability.RemoveElement;
                OfficeContentSafetyFinding finding = builder.Add(
                    OfficeContentConcealmentKind.HiddenContainer,
                    OfficeContentSafetyRisk.ContextDependent,
                    slideLocation + "/Shape[" + (++shapeIndex).ToString(CultureInfo.InvariantCulture) + "](" + (shape.Name ?? shape.ShapeContentType.ToString()) + ")",
                    "The owning slide is hidden from the ordinary slide show.",
                    text,
                    capability,
                    inspectTextIntegrityEvidence: false);
                if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForShapeContent(shape);
                InspectPowerPointChargedText(shape.OwnerPartRef, shape.XmlElement.ContentDescendants(SafetyDrawing, "t"), finding.Location, builder, targets);
            }
        } else {
            InspectPowerPointSlideRuns(slide, slideLocation, slideWidth, slideHeight, builder, targets);
        }

        if (builder.Options.IncludeNonPrimaryContent) {
            InspectPowerPointAlternativeText(part, root, slideLocation, builder, targets);
            InspectPowerPointNotes(slide, slideLocation, builder, targets);
            InspectPowerPointComments(slide, slideLocation, builder, targets);
        }
    }

    private static void InspectPowerPointSlideRuns(
        PowerPointSlide slide,
        string slideLocation,
        long slideWidth,
        long slideHeight,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, PowerPointCleanupTarget>? targets) {
        PowerPointPartRef part = slide.PartRef;
        OfficeXmlNode root = part.Root;
        OfficeXmlNode scheme = PowerPointChartPart.HostScheme(part, "clrScheme");
        var concealedOwners = new HashSet<OfficeXmlNode>();
        int runIndex = 0;
        foreach (OfficeXmlNode run in root.ContentDescendants(SafetyDrawing, "r")) {
            OfficeXmlNode textNode = run.Child(SafetyDrawing, "t");
            string text = textNode.InnerText;
            if (string.IsNullOrWhiteSpace(text)) continue;
            OfficeXmlNode owner = FindPowerPointDrawingOwner(run);
            string location = slideLocation + "/Run[" + (++runIndex).ToString(CultureInfo.InvariantCulture) + "]";
            if (owner.Exists && TryGetPowerPointOwnerConcealment(owner, slideWidth, slideHeight, out OfficeContentConcealmentKind ownerKind, out string ownerEvidence)) {
                if (!concealedOwners.Add(owner)) continue;
                string ownerText = string.Concat(owner.ContentDescendants(SafetyDrawing, "t").Select(item => item.InnerText));
                OfficeContentSafetyFinding ownerFinding = builder.Add(
                    ownerKind,
                    OfficeContentSafetyRisk.ContextDependent,
                    slideLocation + "/Shape(" + GetPowerPointShapeName(owner) + ")",
                    ownerEvidence,
                    ownerText,
                    OfficeContentCleanupCapability.RemoveElement,
                    inspectTextIntegrityEvidence: false);
                if (targets != null) targets[ownerFinding.Id] = PowerPointCleanupTarget.ForElement(part, owner);
                InspectPowerPointChargedText(part, owner.ContentDescendants(SafetyDrawing, "t"), ownerFinding.Location, builder, targets);
                continue;
            }

            OfficeXmlNode properties = run.Child(SafetyDrawing, "rPr");
            OfficeXmlNode defaults = run.Parent.AncestorOrSelf(SafetyDrawing, "p")
                .Child(SafetyDrawing, "pPr").Child(SafetyDrawing, "defRPr");
            int? fontSize = properties.Int32Attribute("sz") ?? defaults.Int32Attribute("sz");
            OfficeXmlNode foregroundFill = properties.Child(SafetyDrawing, "solidFill");
            if (foregroundFill.IsNone) foregroundFill = defaults.Child(SafetyDrawing, "solidFill");
            bool transparent = IsPowerPointTransparent(foregroundFill);
            OfficeContentConcealmentKind? kind = null;
            string? evidence = null;
            if (fontSize.HasValue && fontSize.Value / 100D <= builder.Options.MaximumTinyFontSize.ToPoints()) {
                kind = OfficeContentConcealmentKind.TinyText;
                evidence = "The effective explicit PowerPoint run font size is " + (fontSize.Value / 100D).ToString("0.###", CultureInfo.InvariantCulture) + "pt.";
            } else if (transparent) {
                kind = OfficeContentConcealmentKind.TransparentText;
                evidence = "The explicit PowerPoint run color is fully or nearly transparent.";
            } else if (foregroundFill.Exists && TryResolvePowerPointBackground(owner, slide, scheme, out OfficeColor background) &&
                       OfficeOpenXmlThemeColorResolver.ResolveColor(foregroundFill, scheme) is OfficeColor foreground &&
                       OfficeColorContrast.ContrastRatio(foreground, background) < builder.Options.MinimumVisibleContrastRatio) {
                double ratio = OfficeColorContrast.ContrastRatio(foreground, background);
                kind = OfficeContentConcealmentKind.LowContrastText;
                evidence = "The explicit PowerPoint run/background contrast ratio is " + ratio.ToString("0.###", CultureInfo.InvariantCulture) + ".";
            }

            if (kind.HasValue) {
                OfficeContentSafetyFinding finding = builder.Add(kind.Value, OfficeContentSafetyRisk.ContextDependent, location, evidence!, text, OfficeContentCleanupCapability.RemoveElement, inspectTextIntegrityEvidence: false);
                if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForElement(part, run);
            }
            if (textNode.Exists) {
                IReadOnlyList<OfficeContentSafetyFinding> unicode = kind.HasValue
                    ? builder.InspectChargedTextIntegrity(location + "/Text", text, OfficeContentCleanupCapability.RemoveText)
                    : builder.InspectVisibleText(location + "/Text", text, OfficeContentCleanupCapability.RemoveText);
                if (targets != null) foreach (OfficeContentSafetyFinding item in unicode) targets[item.Id] = PowerPointCleanupTarget.ForTextRange(part, textNode, item);
            }
        }

        foreach (OfficeXmlNode field in root.ContentDescendants(SafetyDrawing, "fld")) {
            OfficeXmlNode textNode = field.Child(SafetyDrawing, "t");
            string text = textNode.InnerText;
            if (!string.IsNullOrWhiteSpace(text)) {
                string location = slideLocation + "/Field(" + (field.Attribute("id") ?? "unknown") + ")";
                IReadOnlyList<OfficeContentSafetyFinding> unicode = builder.InspectVisibleText(location, text, OfficeContentCleanupCapability.RemoveText);
                if (targets != null) foreach (OfficeContentSafetyFinding item in unicode) targets[item.Id] = PowerPointCleanupTarget.ForTextRange(part, textNode, item);
            }
        }
    }

    private static void InspectPowerPointChargedText(
        PowerPointPartRef part,
        IEnumerable<OfficeXmlNode> textNodes,
        string location,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, PowerPointCleanupTarget>? targets) {
        int index = 0;
        foreach (OfficeXmlNode textNode in textNodes) {
            string text = textNode.InnerText;
            if (text.Length == 0) continue;
            IReadOnlyList<OfficeContentSafetyFinding> unicode = builder.InspectChargedTextIntegrity(
                location + "/Text[" + (++index).ToString(CultureInfo.InvariantCulture) + "]",
                text,
                OfficeContentCleanupCapability.RemoveText);
            if (targets != null) foreach (OfficeContentSafetyFinding item in unicode) targets[item.Id] = PowerPointCleanupTarget.ForTextRange(part, textNode, item);
        }
    }

    private static bool TryGetPowerPointOwnerConcealment(
        OfficeXmlNode owner,
        long slideWidth,
        long slideHeight,
        out OfficeContentConcealmentKind kind,
        out string evidence) {
        for (OfficeXmlNode candidate = owner; candidate.Exists; candidate = candidate.Parent) {
            OfficeXmlNode nonVisual = FindSafetyDescendant(candidate, SafetyPresentation, "cNvPr");
            if (nonVisual.BooleanAttribute("hidden") == true) {
                kind = OfficeContentConcealmentKind.HiddenByProperty;
                evidence = "The owning PowerPoint shape or group has its native hidden flag enabled.";
                return true;
            }
        }
        OfficeXmlNode offset = FindSafetyDescendant(owner, SafetyDrawing, "off");
        OfficeXmlNode extents = FindSafetyDescendant(owner, SafetyDrawing, "ext");
        long x = offset.Int64Attribute("x") ?? 0L;
        long y = offset.Int64Attribute("y") ?? 0L;
        long width = extents.Int64Attribute("cx") ?? 0L;
        long height = extents.Int64Attribute("cy") ?? 0L;
        if (extents.Exists && (width <= 0L || height <= 0L)) {
            kind = OfficeContentConcealmentKind.ZeroDimension;
            evidence = "The owning PowerPoint shape has zero visible width or height.";
            return true;
        }
        if (offset.Exists && extents.Exists && slideWidth > 0L && slideHeight > 0L &&
            (x + width <= 0L || y + height <= 0L || x >= slideWidth || y >= slideHeight)) {
            kind = OfficeContentConcealmentKind.OffCanvas;
            evidence = "The owning PowerPoint shape is positioned entirely outside the slide canvas.";
            return true;
        }
        kind = default;
        evidence = string.Empty;
        return false;
    }

    private static OfficeXmlNode FindPowerPointDrawingOwner(OfficeXmlNode element) {
        for (OfficeXmlNode parent = element.Parent; parent.Exists; parent = parent.Parent) {
            if (parent.Is(SafetyPresentation, parent.LocalName) && parent.LocalName is "sp" or "graphicFrame" or "pic" or "cxnSp" or "grpSp") {
                return parent;
            }
        }
        return default;
    }

    private static string GetPowerPointShapeName(OfficeXmlNode owner) =>
        FindSafetyDescendant(owner, SafetyPresentation, "cNvPr").Attribute("name") ?? owner.LocalName;

    private static OfficeXmlNode FindSafetyDescendant(OfficeXmlNode parent, int namespaceId, string name) {
        for (OfficeXmlNode node = parent.FirstChild; node.Exists; node = NextFeatureElement(node, parent, descend: !node.IsExtensionMarkup())) {
            if (node.Is(namespaceId, name)) return node;
        }
        return default;
    }

    private static bool IsPowerPointTransparent(OfficeXmlNode fill) {
        int? alpha = FindSafetyDescendant(fill, SafetyDrawing, "alpha").Int32Attribute("val");
        return alpha.HasValue && alpha.Value <= 1000;
    }

    private static bool TryResolvePowerPointBackground(OfficeXmlNode owner, PowerPointSlide slide, OfficeXmlNode scheme, out OfficeColor color) {
        OfficeXmlNode ownerFill = owner.ContentDescendants(SafetyDrawing, "solidFill")
            .FirstOrDefault(fill => fill.Parent.AncestorOrSelf(SafetyDrawing, "rPr").IsNone);
        OfficeColor? resolved = OfficeOpenXmlThemeColorResolver.ResolveColor(ownerFill, scheme);
        if (resolved.HasValue) { color = resolved.Value; return true; }
        PowerPointSlideBackground background = slide.GetBackground();
        if (background.Kind == PowerPointSlideBackgroundKind.SolidColor && OfficeColor.TryParseHex(background.Color ?? string.Empty, out color)) return true;
        color = default;
        return false;
    }

    private static void InspectPowerPointAlternativeText(
        PowerPointPartRef part,
        OfficeXmlNode root,
        string slideLocation,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, PowerPointCleanupTarget>? targets) {
        int index = 0;
        foreach (OfficeXmlNode properties in root.ContentDescendants(SafetyPresentation, "cNvPr")) {
            foreach ((string Attribute, string Text) item in new[] {
                ("descr", properties.Attribute("descr") ?? string.Empty),
                ("title", properties.Attribute("title") ?? string.Empty)
            }) {
                if (string.IsNullOrWhiteSpace(item.Text)) continue;
                OfficeContentSafetyFinding finding = builder.Add(
                    OfficeContentConcealmentKind.NonPrimaryContent,
                    OfficeContentSafetyRisk.Informational,
                    slideLocation + "/AlternativeText[" + (++index).ToString(CultureInfo.InvariantCulture) + "]/@" + item.Attribute,
                    "The text is stored as PowerPoint shape alternative text rather than painted slide text.",
                    item.Text,
                    OfficeContentCleanupCapability.RemoveText);
                if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForAttribute(part, properties, item.Attribute);
            }
        }
    }

    private static void InspectPowerPointNotes(
        PowerPointSlide slide,
        string slideLocation,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, PowerPointCleanupTarget>? targets) {
        PowerPointPartRef notes = slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
        string text = string.Concat(notes.Root.ContentDescendants(SafetyDrawing, "t").Select(item => item.InnerText));
        if (string.IsNullOrWhiteSpace(text)) return;
        OfficeContentSafetyFinding finding = builder.Add(
            OfficeContentConcealmentKind.NonPrimaryContent,
            OfficeContentSafetyRisk.Informational,
            slideLocation + "/Notes",
            "The text is stored in speaker notes rather than the painted slide canvas.",
            text,
            OfficeContentCleanupCapability.RemoveText);
        if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForDescendantText(notes, notes.Root);
    }

    private static void InspectPowerPointComments(
        PowerPointSlide slide,
        string slideLocation,
        OfficeContentSafetyBuilder builder,
        IDictionary<string, PowerPointCleanupTarget>? targets) {
        int index = 0;
        PowerPointPartRef classicPart = slide.PartRef.RelatedPart(ClassicCommentsRelationship);
        foreach (OfficeXmlNode comment in classicPart.Root.Children(SafetyPresentation, "cm")) {
            string text = comment.Child(SafetyPresentation, "text").InnerText;
            if (string.IsNullOrWhiteSpace(text)) continue;
            OfficeContentSafetyFinding finding = builder.Add(
                OfficeContentConcealmentKind.NonPrimaryContent,
                OfficeContentSafetyRisk.Informational,
                slideLocation + "/ClassicComment[" + (++index).ToString(CultureInfo.InvariantCulture) + "]",
                "The text is stored in a classic review comment rather than the slide canvas.",
                text,
                OfficeContentCleanupCapability.RemoveElement);
            if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForElement(classicPart, comment);
        }
        foreach (PowerPointPartRef part in slide.PartRef.RelatedParts(ModernReviewCommentsRelationship)) {
            foreach (OfficeXmlNode comment in part.Root.Children()) {
                if (!comment.Is(ModernReviewNamespace, "cm")) continue;
                string text = ReadSafetyModernCommentText(comment);
                if (!string.IsNullOrWhiteSpace(text)) {
                    OfficeContentSafetyFinding finding = builder.Add(
                        OfficeContentConcealmentKind.NonPrimaryContent,
                        OfficeContentSafetyRisk.Informational,
                        slideLocation + "/ModernComment[" + (++index).ToString(CultureInfo.InvariantCulture) + "]",
                        "The text is stored in a modern review comment rather than the slide canvas.",
                        text,
                        OfficeContentCleanupCapability.RemoveElement);
                    if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForElement(part, comment);
                }
                foreach (OfficeXmlNode reply in comment.Child(ModernReviewNamespace, "replyLst").Children()) {
                    if (!reply.Is(ModernReviewNamespace, "reply")) continue;
                    string replyText = ReadSafetyModernCommentText(reply);
                    if (string.IsNullOrWhiteSpace(replyText)) continue;
                    OfficeContentSafetyFinding finding = builder.Add(
                        OfficeContentConcealmentKind.NonPrimaryContent,
                        OfficeContentSafetyRisk.Informational,
                        slideLocation + "/ModernCommentReply[" + (++index).ToString(CultureInfo.InvariantCulture) + "]",
                        "The text is stored in a modern review-comment reply rather than the slide canvas.",
                        replyText,
                        OfficeContentCleanupCapability.RemoveElement);
                    if (targets != null) targets[finding.Id] = PowerPointCleanupTarget.ForElement(part, reply);
                }
            }
        }
    }

    private static string ReadSafetyModernCommentText(OfficeXmlNode comment) {
        var text = new StringBuilder();
        bool hasParagraph = false;
        foreach (OfficeXmlNode paragraph in comment.Child(ModernReviewNamespace, "txBody").Children(SafetyDrawing, "p")) {
            if (hasParagraph) text.Append('\n');
            hasParagraph = true;
            for (OfficeXmlNode item = paragraph.FirstChild; item.Exists;
                 item = NextFeatureElement(item, paragraph, descend: !item.IsExtensionMarkup())) {
                if (item.Is(SafetyDrawing, "t")) text.Append(item.InnerText);
                else if (item.Is(SafetyDrawing, "br")) text.Append('\n');
            }
        }
        return text.ToString();
    }

    private sealed class PowerPointCleanupTarget : IEquatable<PowerPointCleanupTarget> {
        private readonly PowerPointPartRef _part;
        private readonly OfficeXmlNode _element;
        private readonly PowerPointCleanupOperation _operation;
        private readonly string? _attribute;
        private readonly PowerPointShape? _shape;
        private readonly int? _offset;
        private readonly int? _length;
        private readonly string? _expected;
        private PowerPointCleanupTarget(PowerPointPartRef part, OfficeXmlNode element, PowerPointCleanupOperation operation,
            string? attribute = null, PowerPointShape? shape = null, int? offset = null, int? length = null, string? expected = null) {
            _part = part;
            _element = element;
            _operation = operation;
            _attribute = attribute;
            _shape = shape;
            _offset = offset;
            _length = length;
            _expected = expected;
        }

        internal static PowerPointCleanupTarget ForElement(PowerPointPartRef part, OfficeXmlNode element) =>
            new(part, element, PowerPointCleanupOperation.Element);

        internal static PowerPointCleanupTarget ForDescendantText(PowerPointPartRef part, OfficeXmlNode element) =>
            new(part, element, PowerPointCleanupOperation.DescendantText);

        internal static PowerPointCleanupTarget ForAttribute(PowerPointPartRef part, OfficeXmlNode element, string attribute) =>
            new(part, element, PowerPointCleanupOperation.Attribute, attribute);

        internal static PowerPointCleanupTarget ForShapeContent(PowerPointShape shape) =>
            new(shape.OwnerPartRef, shape.XmlElement, PowerPointCleanupOperation.ShapeContent, shape: shape);

        internal static PowerPointCleanupTarget ForTextRange(PowerPointPartRef part, OfficeXmlNode text, OfficeContentSafetyFinding finding) =>
            new(part, text, PowerPointCleanupOperation.TextRange, offset: finding.SourceTextOffset, length: finding.SourceTextLength,
                expected: text.InnerText.Substring(finding.SourceTextOffset!.Value, finding.SourceTextLength!.Value));

        internal void Remove() {
            switch (_operation) {
                case PowerPointCleanupOperation.TextRange:
                    string current = _element.InnerText;
                    int offset = _offset!.Value;
                    int length = _length!.Value;
                    if (offset > current.Length - length || !string.Equals(current.Substring(offset, length), _expected, StringComparison.Ordinal)) {
                        throw new InvalidOperationException("The selected Unicode text range no longer matches the inspected PowerPoint text node.");
                    }
                    _element.SetInnerText(current.Remove(offset, length));
                    break;
                case PowerPointCleanupOperation.Element:
                    OfficeXmlNode runText = _element.Is(SafetyDrawing, "r") ? _element.Child(SafetyDrawing, "t") : default;
                    if (runText.Exists) runText.SetInnerText(string.Empty);
                    else if (_element.Tree is { } tree) tree.RemoveKeepingAdjacentMarkup(_element.Node);
                    else _element.Remove();
                    break;
                case PowerPointCleanupOperation.ShapeContent:
                    if (_shape is PowerPointTextBox textBox) textBox.Text = string.Empty;
                    else _shape!.Remove();
                    return;
                case PowerPointCleanupOperation.DescendantText:
                    foreach (OfficeXmlNode text in _element.ContentDescendants(SafetyDrawing, "t")) text.Remove();
                    break;
                case PowerPointCleanupOperation.Attribute:
                    _element.RemoveAttribute(_attribute!);
                    break;
            }
            _part.SaveRootEdited();
        }

        public bool Equals(PowerPointCleanupTarget? other) => other != null && _element == other._element && _operation == other._operation &&
            string.Equals(_attribute, other._attribute, StringComparison.Ordinal) && _offset == other._offset && _length == other._length;

        public override bool Equals(object? obj) => Equals(obj as PowerPointCleanupTarget);

        public override int GetHashCode() {
            unchecked {
                return (_element.GetHashCode() * 397) ^ ((int)_operation * 31) ^ (_attribute?.GetHashCode() ?? 0) ^ (_offset ?? 0);
            }
        }

        private enum PowerPointCleanupOperation { Element, DescendantText, Attribute, ShapeContent, TextRange }
    }
}
