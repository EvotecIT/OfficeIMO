using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.ContentSafety;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>Inspects bounded SVG text for native, computed, geometric, clipping, compositing, and contrast concealment.</summary>
    /// <param name="svgBytes">UTF-8 SVG markup.</param>
    /// <param name="options">Inspection limits and policy.</param>
    /// <param name="readerOptions">SVG parser, viewport, and visual-comparison limits.</param>
    /// <param name="cancellationToken">Cancels parsing and visual comparison.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static OfficeContentSafetyReport InspectContentSafety(
#pragma warning restore RS0026
        byte[] svgBytes,
        OfficeContentSafetyOptions? options = null,
        OfficeSvgDrawingReaderOptions? readerOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(svgBytes);
        readerOptions = OfficeSvgDrawingReaderOptions.WithCancellation(readerOptions, cancellationToken);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        SvgContentSafetyDocument document = LoadSvgContentSafetyDocument(svgBytes, effective, readerOptions);
        return InspectSvgContentSafetyDocument(document, svgBytes, effective, readerOptions, targets: null);
    }

    /// <summary>Inspects a bounded SVG file without treating concealment as evidence of AI authorship.</summary>
    /// <param name="path">Path to the SVG file.</param>
    /// <param name="options">Inspection limits and policy.</param>
    /// <param name="readerOptions">SVG parser, viewport, and visual-comparison limits.</param>
    /// <param name="cancellationToken">Cancels parsing and visual comparison.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static OfficeContentSafetyReport InspectContentSafety(
#pragma warning restore RS0026
        string path,
        OfficeContentSafetyOptions? options = null,
        OfficeSvgDrawingReaderOptions? readerOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeContentSafetyOptions effective = options ?? new OfficeContentSafetyOptions();
        return InspectContentSafety(OfficeContentSafetyInputGuard.ReadAllBytes(path, effective), effective, readerOptions, cancellationToken);
    }

    /// <summary>Removes only exact current SVG findings selected by the caller and then reopens and reinspects the result.</summary>
    /// <param name="svgBytes">UTF-8 SVG markup.</param>
    /// <param name="selection">Findings to remove.</param>
    /// <param name="options">Cleanup and inspection policy.</param>
    /// <param name="readerOptions">SVG parser, viewport, and visual-comparison limits.</param>
    /// <param name="cancellationToken">Cancels parsing, inspection, and visual comparison.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static OfficeContentCleanupResult RemoveSelectedContent(
#pragma warning restore RS0026
        byte[] svgBytes,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null,
        OfficeSvgDrawingReaderOptions? readerOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(svgBytes);
        readerOptions = OfficeSvgDrawingReaderOptions.WithCancellation(readerOptions, cancellationToken);
        ArgumentNullException.ThrowIfNull(selection);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();

        OfficeContentSafetyReport before = InspectContentSafety(svgBytes, options.Inspection, readerOptions);
        IReadOnlyList<OfficeContentSafetyFinding> selected = OfficeContentSafetyBuilder.ResolveSelection(before, selection);
        if (selected.Count == 0) {
            return new OfficeContentCleanupResult(
                (byte[])svgBytes.Clone(),
                before,
                before,
                Array.Empty<OfficeContentCleanupChange>());
        }

        SvgContentSafetyDocument document = LoadSvgContentSafetyDocument(svgBytes, options.Inspection, readerOptions);
        var targets = new Dictionary<string, SvgContentSafetyTarget>(StringComparer.Ordinal);
        OfficeContentSafetyReport current = InspectSvgContentSafetyDocument(document, svgBytes, options.Inspection, readerOptions, targets);
        IReadOnlyList<OfficeContentSafetyFinding> currentSelection = OfficeContentSafetyBuilder.ResolveSelection(current, selection);
        ApplySvgSignatureMutationPolicy(document.Document, options.SignatureMutationPolicy);
        foreach (IGrouping<SvgContentSafetyTarget, OfficeContentSafetyFinding> group in currentSelection
            .OrderByDescending(item => item.SourceTextOffset ?? -1)
            .GroupBy(item => targets[item.Id])) {
            group.Key.Remove(group);
        }

        byte[] output = SerializeSvgContentSafetyDocument(
            document.Document,
            Math.Min(options.Inspection.MaxInputBytes, MaxInputBytes));
        OfficeContentSafetyReport after = InspectContentSafety(output, options.Inspection, readerOptions);
        OfficeContentCleanupChange[] changes = selected
            .Select(item => new OfficeContentCleanupChange(item.Id, item.Location, item.CleanupCapability))
            .ToArray();
        return new OfficeContentCleanupResult(output, before, after, changes);
    }

    private static void ApplySvgSignatureMutationPolicy(
        XDocument document,
        OfficeSignatureMutationPolicy policy) {
        XNamespace xmlDsig = "http://www.w3.org/2000/09/xmldsig#";
        XElement[] signatures = document.Descendants(xmlDsig + "Signature").ToArray();
        if (signatures.Length == 0) return;
        if (policy == OfficeSignatureMutationPolicy.BlockSave) {
            throw new InvalidOperationException(
                "Cleaning SVG content would invalidate an XML digital signature. Choose an explicit signature mutation policy.");
        }
        if (policy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) {
            foreach (XElement signature in signatures) signature.Remove();
        }
    }

    /// <summary>Atomically writes an explicitly cleaned SVG artifact.</summary>
    /// <param name="inputPath">Path to the SVG file.</param>
    /// <param name="outputPath">Path the cleaned SVG is written to.</param>
    /// <param name="selection">Findings to remove.</param>
    /// <param name="options">Cleanup and inspection policy.</param>
    /// <param name="readerOptions">SVG parser, viewport, and visual-comparison limits.</param>
    /// <param name="cancellationToken">Cancels parsing, inspection, and visual comparison.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static OfficeContentCleanupResult RemoveSelectedContent(
#pragma warning restore RS0026
        string inputPath,
        string outputPath,
        OfficeContentCleanupSelection selection,
        OfficeContentCleanupOptions? options = null,
        OfficeSvgDrawingReaderOptions? readerOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(inputPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        options ??= new OfficeContentCleanupOptions();
        options.Validate();
        byte[] input = OfficeContentSafetyInputGuard.ReadAllBytes(inputPath, options.Inspection);
        OfficeContentCleanupResult result = RemoveSelectedContent(input, selection, options, readerOptions, cancellationToken);
        OfficeFileCommit.WriteAllBytes(outputPath, result.Output);
        return result;
    }

    private static SvgContentSafetyDocument LoadSvgContentSafetyDocument(
        byte[] svgBytes,
        OfficeContentSafetyOptions options,
        OfficeSvgDrawingReaderOptions? readerOptions) {
        if (!TryResolveDefaultFontFamily(readerOptions, out _)) {
            throw new ArgumentException("The SVG default font family is invalid.", nameof(readerOptions));
        }
        OfficeContentSafetyInputGuard.ValidateBytes(svgBytes, options);
        if (!TryReadBoundedDocument(
                svgBytes,
                readerOptions,
                allowUnresolvedViewport: false,
                maximumCharactersInDocument: options.MaxCharacters,
                out _,
                out int maximumElements,
                out double maximumViewportDimension,
                out double maximumViewportPixels,
                out double viewX,
                out double viewY,
                out double viewWidth,
                out double viewHeight,
                out double viewportWidth,
                out double viewportHeight)) {
            throw new InvalidDataException("The SVG is malformed or exceeds the bounded SVG parser or viewport limits.");
        }

        var settings = new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Ignore,
            XmlResolver = null,
            MaxCharactersInDocument = Math.Min(options.MaxCharacters, Math.Min(options.MaxInputBytes, MaxInputBytes)),
            MaxCharactersFromEntities = 0,
            IgnoreWhitespace = false
        };
        XDocument parsed;
        using (var stream = new MemoryStream(svgBytes, writable: false))
        using (XmlReader reader = XmlReader.Create(stream, settings)) {
            parsed = XDocument.Load(reader, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        }
        if (parsed.DescendantNodes().OfType<XProcessingInstruction>().Any(instruction =>
                instruction.Target.Equals("xml-stylesheet", StringComparison.OrdinalIgnoreCase))) {
            throw new InvalidDataException("The SVG uses an XML stylesheet processing instruction outside the bounded native subset.");
        }
        XElement root = parsed.Root ?? throw new InvalidDataException("The SVG has no root element.");
        if (!root.Name.LocalName.Equals("svg", StringComparison.Ordinal)) {
            throw new InvalidDataException("The SVG root element name must match XML SVG casing.");
        }
        if (root.Name.NamespaceName.Length > 0 &&
            !root.Name.NamespaceName.Equals("http://www.w3.org/2000/svg", StringComparison.Ordinal)) {
            throw new InvalidDataException("The SVG root must use the standard SVG namespace or no namespace.");
        }
        if (root.Attributes().Any(IsInvalidSvgRootViewportAttribute)) {
            throw new InvalidDataException("The SVG uses a namespaced or case-mismatched root viewport attribute outside XML SVG geometry.");
        }
        XNamespace svgNamespace = root.Name.Namespace;
        if (root.DescendantsAndSelf()
                .Where(element => IsNativeSvgElement(element, svgNamespace))
                .Any(HasUnsupportedSvgViewportSyntax)) {
            throw new InvalidDataException("The SVG uses viewport syntax outside the bounded case-sensitive SVG grammar.");
        }
        if (root.DescendantsAndSelf()
                .Where(element => IsNativeSvgElement(element, svgNamespace))
                .Any(HasUnsupportedSvgTransformSyntax)) {
            throw new InvalidDataException("The SVG uses transform syntax outside the bounded SVG grammar.");
        }
        if (root.DescendantsAndSelf().Where(element => IsNativeSvgElement(element, svgNamespace)).Any(element =>
                element.Attributes().Any(attribute =>
                    attribute.Name.NamespaceName.Length == 0 &&
                    attribute.Name.LocalName.Equals(attribute.Name.LocalName.ToLowerInvariant(), StringComparison.Ordinal) &&
                    IsSvgPresentationPropertyName(attribute.Name.LocalName) &&
                    IsUnsupportedSvgCssWideKeyword(RemoveSvgCssComments(attribute.Value))))) {
            throw new InvalidDataException("The SVG uses unsupported revert cascade semantics in a presentation attribute.");
        }
        if (root.DescendantsAndSelf().Where(element => IsNativeSvgElement(element, svgNamespace)).Any(element =>
                element.Attributes().Any(attribute =>
                    attribute.Name.NamespaceName.Length == 0 &&
                    attribute.Name.LocalName.Equals(attribute.Name.LocalName.ToLowerInvariant(), StringComparison.Ordinal) &&
                    IsSvgPresentationPropertyName(attribute.Name.LocalName) &&
                    HasSvgCssCommentInsideUnquotedUrl(attribute.Value)))) {
            throw new InvalidDataException("The SVG uses a CSS comment inside an unquoted URL token outside the bounded native CSS subset.");
        }
        if (root.DescendantsAndSelf().Where(element => IsNativeSvgElement(element, svgNamespace)).Any(element =>
                element.Attributes().Any(attribute =>
                    attribute.Name.NamespaceName.Length == 0 &&
                    attribute.Name.LocalName.Equals(attribute.Name.LocalName.ToLowerInvariant(), StringComparison.Ordinal) &&
                    IsSvgPresentationPropertyName(attribute.Name.LocalName) &&
                    RemoveSvgCssComments(attribute.Value).IndexOf('\\') >= 0))) {
            throw new InvalidDataException("The SVG uses escaped presentation-attribute syntax outside the bounded native CSS subset.");
        }
        if (root.DescendantsAndSelf().Where(element => IsNativeSvgElement(element, svgNamespace)).Any(element =>
                element.Attributes().Any(attribute =>
                    attribute.Name.NamespaceName.Length == 0 &&
                    attribute.Name.LocalName.Equals(attribute.Name.LocalName.ToLowerInvariant(), StringComparison.Ordinal) &&
                    IsSvgPresentationPropertyName(attribute.Name.LocalName) &&
                    ContainsNonSvgCssWhitespace(RemoveSvgCssComments(attribute.Value))))) {
            throw new InvalidDataException("The SVG uses non-CSS whitespace in a presentation attribute outside the bounded native CSS subset.");
        }
        if (root.DescendantsAndSelf().Where(element => IsNativeSvgElement(element, svgNamespace)).Any(element =>
                element.Attributes().Any(attribute =>
                    attribute.Name.NamespaceName.Length == 0 &&
                    attribute.Name.LocalName.Equals(attribute.Name.LocalName.ToLowerInvariant(), StringComparison.Ordinal) &&
                    IsSvgPresentationPropertyName(attribute.Name.LocalName) &&
                    ContainsUnsupportedSvgCssMathFunction(RemoveSvgCssComments(attribute.Value))))) {
            throw new InvalidDataException("The SVG uses CSS math functions outside the bounded native presentation-attribute subset.");
        }
        if (root.DescendantsAndSelf().Where(element => IsNativeSvgElement(element, svgNamespace))
            .Any(HasUnsupportedSvgTextPositioningLength)) {
            throw new InvalidDataException("The SVG uses unsupported text-positioning lengths outside the bounded native layout subset.");
        }
        if (ExceedsSvgElementNestingLimit(root)) {
            throw new InvalidDataException("The SVG exceeds the bounded element-nesting limit.");
        }
        int maximumVisualComparisons = readerOptions?.MaxContentSafetyVisualComparisons ??
            OfficeSvgDrawingReaderOptions.DefaultMaxContentSafetyVisualComparisons;
        long maximumVisualPixels = readerOptions?.MaxContentSafetyVisualPixels ??
            OfficeSvgDrawingReaderOptions.DefaultMaxContentSafetyVisualPixels;
        if (maximumVisualComparisons < 0 ||
            maximumVisualComparisons > OfficeSvgDrawingReaderOptions.MaxAllowedContentSafetyVisualComparisons) {
            throw new ArgumentOutOfRangeException(nameof(readerOptions), "The SVG content-safety comparison count is outside the supported range.");
        }
        if (maximumVisualPixels <= 0 ||
            maximumVisualPixels > OfficeSvgDrawingReaderOptions.MaxAllowedContentSafetyVisualPixels) {
            throw new ArgumentOutOfRangeException(nameof(readerOptions), "The SVG content-safety pixel-work budget is outside the supported range.");
        }
        return new SvgContentSafetyDocument(
            parsed,
            root,
            maximumElements,
            maximumViewportDimension,
            maximumViewportPixels,
            viewX,
            viewY,
            viewWidth,
            viewHeight,
            viewportWidth,
            viewportHeight,
            maximumVisualComparisons,
            maximumVisualPixels);
    }

    private static bool HasUnsupportedSvgTextPositioningLength(XElement element) {
        if (!element.AncestorsAndSelf().Any(ancestor => ancestor.Name.LocalName.Equals("text", StringComparison.Ordinal))) {
            return false;
        }
        foreach (string name in new[] { "x", "y", "dx", "dy" }) {
            string? value = element.Attribute(name)?.Value;
            if (string.IsNullOrWhiteSpace(value)) continue;
            if (ContainsNonSvgCssWhitespace(value!) || HasMalformedSvgListSeparators(value!)) return true;
            string[] tokens = value!.Split(new[] { ' ', '\t', '\r', '\n', ',' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0 || tokens.Length > MaximumTextRuns) return true;
            foreach (string token in tokens) {
                // The x-height of the viewer's font decides where an ex position lands, so it can't be inspected.
                if (token.EndsWith("ex", StringComparison.OrdinalIgnoreCase) || !TryTextPositionLength(token, 1D, 1D, out _, out _)) return true;
            }
        }
        string? rotation = element.Attribute("rotate")?.Value;
        if (!string.IsNullOrWhiteSpace(rotation)) {
            if (ContainsNonSvgCssWhitespace(rotation!) || HasMalformedSvgListSeparators(rotation!)) return true;
            string[] tokens = rotation!.Split(new[] { ' ', '\t', '\r', '\n', ',' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0 || tokens.Length > MaximumTextRuns) return true;
            foreach (string token in tokens) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
                    double.IsNaN(value) || double.IsInfinity(value)) return true;
            }
        }
        return false;
    }

    private static bool HasMalformedSvgListSeparators(string value) {
        bool hasTokenSinceComma = false;
        foreach (char character in value) {
            if (character == ',') {
                if (!hasTokenSinceComma) return true;
                hasTokenSinceComma = false;
            } else if (!IsSvgCssWhitespace(character)) {
                hasTokenSinceComma = true;
            }
        }
        return !hasTokenSinceComma;
    }

    private static bool IsInvalidSvgRootViewportAttribute(XAttribute attribute) {
        if (attribute.IsNamespaceDeclaration) return false;
        string? expected = attribute.Name.LocalName.ToLowerInvariant() switch {
            "width" => "width",
            "height" => "height",
            "viewbox" => "viewBox",
            "preserveaspectratio" => "preserveAspectRatio",
            _ => null
        };
        return expected != null &&
            (attribute.Name.NamespaceName.Length != 0 || !attribute.Name.LocalName.Equals(expected, StringComparison.Ordinal));
    }

    private static bool HasUnsupportedSvgViewportSyntax(XElement element) {
        string name = element.Name.LocalName;
        foreach (string dimensionName in new[] { "width", "height" }) {
            XAttribute? dimension = element.Attribute(dimensionName);
            if (dimension != null && ContainsNonSvgCssWhitespace(dimension.Value)) return true;
            // Drawing ignores an invalid size. Here a guessed viewport could hide readable text.
            if (dimension != null && element.Parent == null && !string.IsNullOrWhiteSpace(dimension.Value) &&
                !dimension.Value.Trim().Equals("auto", StringComparison.OrdinalIgnoreCase) && !TryViewportLength(dimension.Value, 1D, out _, out _)) return true;
        }
        bool acceptsViewBox = name is "svg" or "symbol" or "marker" or "pattern" or "view";
        bool acceptsPreserveAspectRatio = acceptsViewBox || name.Equals("image", StringComparison.Ordinal);
        XAttribute? viewBox = acceptsViewBox ? element.Attribute("viewBox") : null;
        if (viewBox != null &&
            (ContainsNonSvgCssWhitespace(viewBox.Value) ||
             !TryParseNumberList(viewBox.Value, out IReadOnlyList<double> values) ||
             values.Count != 4)) return true;
        XAttribute? preserveAspectRatio = acceptsPreserveAspectRatio ? element.Attribute("preserveAspectRatio") : null;
        return preserveAspectRatio != null &&
            !TryParsePreserveAspectRatio(preserveAspectRatio.Value, out _, out _);
    }

    private static bool HasUnsupportedSvgTransformSyntax(XElement element) {
        foreach (string name in new[] { "transform", "gradientTransform", "patternTransform" }) {
            XAttribute? attribute = element.Attribute(name);
            if (attribute == null) continue;
            if (name.Equals("transform", StringComparison.Ordinal) &&
                (IsSvgIdentityTransformValue(attribute.Value) || IsSvgCssWideKeyword(attribute.Value))) continue;
            if (!OfficeSvgTransformParser.TryParse(attribute.Value, out _)) return true;
        }
        return false;
    }

    private static bool ContainsUnsupportedSvgCssMathFunction(string value) {
        foreach (string name in new[] {
            "calc", "min", "max", "clamp", "round", "mod", "rem", "sin", "cos", "tan",
            "asin", "acos", "atan", "atan2", "pow", "sqrt", "hypot", "log", "exp", "abs", "sign"
        }) {
            if (ContainsPotentialCssIdentifier(value, name)) return true;
        }
        return false;
    }

    private static byte[] SerializeSvgContentSafetyDocument(XDocument document, long maximumBytes) {
        using var output = new MemoryStream();
        var settings = new XmlWriterSettings {
            Encoding = new UTF8Encoding(false),
            Indent = false,
            OmitXmlDeclaration = document.Declaration == null,
            NewLineHandling = NewLineHandling.None
        };
        using (XmlWriter writer = XmlWriter.Create(output, settings)) document.Save(writer);
        if (output.Length > maximumBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.ContentSafety, "MaxInputBytes", maximumBytes, message: "The serialized SVG exceeds the configured output-byte limit.");
        }
        return output.ToArray();
    }
}
