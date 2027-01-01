using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumElementReferenceDepth = 16;

    private enum SvgElementReferenceEntryResult {
        Invalid,
        Cycle,
        DepthExceeded,
        Entered
    }

    private static void AddReferencedElement(
        XElement use,
        OfficeDrawing drawing,
        SvgPaintContext style,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        if (!references.TryEnter(use, out string referenceId, out XElement? target)) {
            unsupported++;
            return;
        }

        try {
            string targetName = target!.Name.LocalName.ToLowerInvariant();
            if (targetName is "defs" or "lineargradient" or "radialgradient" or "stop") {
                unsupported++;
                return;
            }
            if (!TryOptionalUseLength(use, "x", drawing.Width, out double x) || !TryOptionalUseLength(use, "y", drawing.Height, out double y)) {
                unsupported++;
                return;
            }
            OfficeTransform placement = OfficeTransform.Translate(x, y).Then(transform);
            SetUseContextPaint(use, target, drawing, ref style, paintServers, references, transform, placement, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded);
            if (targetName == "symbol") {
                AddReferencedSymbol(use, target, drawing, style, paintServers, references, transform,
                    viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
                return;
            }
            AddElement(target, drawing, style, paintServers, references, placement, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        } finally {
            references.Exit(referenceId);
        }
    }

    private static bool TryOptionalUseLength(XElement use, string name, double reference, out double value) {
        string? text = use.Attribute(name)?.Value;
        if (string.IsNullOrWhiteSpace(text)) {
            value = 0D;
            return true;
        }
        return TryViewportLength(text, reference, out value, out _);
    }

    private sealed class SvgElementReferenceRegistry {
        internal bool RetainSourceElementIds { get; set; }
        internal int MaxGeometryCommands { get; set; } = MaximumSvgPathCommands;
        private bool? _usesContextPaint;

        /// <summary>Whether the document paints anything with context-fill or context-stroke.</summary>
        internal bool UsesContextPaint => _usesContextPaint ??= _definitions.Root.DescendantsAndSelf()
            .Any(item => item.Attributes().Any(attribute => attribute.Value.IndexOf("context-", StringComparison.OrdinalIgnoreCase) >= 0));

        private readonly SvgDefinitionRegistry _definitions;
        private readonly ISet<string> _activeIds = new HashSet<string>(StringComparer.Ordinal);
        private readonly Dictionary<IOfficeFontProgram, byte[]> _shapingFonts = new Dictionary<IOfficeFontProgram, byte[]>();
        private const int MaximumExpandedTextCharacters = 131_072;
        private int _expandedTextCharacters;
        private int _patternStrokeOperations;
        internal const int MaximumNestedPatternTiles = 65_536;
        private long _nestedPatternTiles;
        internal const double MaximumIntermediateSurfacePixels = 64_000_000D;
        private double _intermediateSurfacePixels;
        private double _filterPixelWork;
        // Finer filter grids improve the picture but are not needed for it, so they draw on their own allowance.
        private const double MaximumFilterRefinementWork = 512_000_000D;
        private double _filterRefinementWork;
        private const long MaximumEmbeddedRasterBytes = 64L * 1024L * 1024L;
        private long _embeddedRasterBytes;
        private readonly Dictionary<XAttribute, (byte[] Bytes, string ContentType, OfficeImageInfo Info)> _embeddedRasters =
            new Dictionary<XAttribute, (byte[] Bytes, string ContentType, OfficeImageInfo Info)>();
        private const int MaximumForeignObjectRenderCalls = 128;
        private const long MaximumForeignObjectSourceCharacters = 8L * 1024L * 1024L;
        private const double MaximumForeignObjectPixels = 64_000_000D;
        private int _foreignObjectRenderCalls;
        private long _foreignObjectSourceCharacters;
        private long _foreignObjectSerializedCharacters;
        private double _foreignObjectPixels;
        private const double MaximumMarkerScenePixels = 64_000_000D;
        private double _markerScenePixels;
        private readonly Dictionary<(XElement Element, double Width, double Height), (OfficeDrawing Drawing, int Elements, double NestedPixels)> _foreignObjects =
            new Dictionary<(XElement Element, double Width, double Height), (OfficeDrawing Drawing, int Elements, double NestedPixels)>();
        private readonly Dictionary<XElement, bool> _foreignObjectHasContent = new Dictionary<XElement, bool>();
        /// <summary>Fallback families by requested family, face and character; null when the requested family has the glyph.</summary>
        internal Dictionary<(string Family, OfficeFontFaceDescriptor Face, string Element, bool Kana), string?> FontCoverage { get; } =
            new Dictionary<(string Family, OfficeFontFaceDescriptor Face, string Element, bool Kana), string?>();
        internal OfficeCffOperationBudget CffOperationBudget { get; private set; } = new OfficeCffOperationBudget();
        /// <summary>How many SVG images contain this document.</summary>
        internal int ImageDepth { get; private set; }

        /// <summary>The font limits that SVG images inside this document share with it.</summary>
        internal SvgFontBudget? FontBudget { get; set; }

        /// <summary>Continues the work budgets of the document that shows this one as an image.</summary>
        internal void ContinueBudgets(SvgElementReferenceRegistry outer) {
            ImageDepth = outer.ImageDepth + 1;
            CffOperationBudget = outer.CffOperationBudget;
            CopyBudgets(outer);
        }

        /// <summary>Takes back the budgets after an embedded image used them.</summary>
        internal void CopyBudgets(SvgElementReferenceRegistry other) {
            _expandedTextCharacters = other._expandedTextCharacters;
            _patternStrokeOperations = other._patternStrokeOperations;
            _nestedPatternTiles = other._nestedPatternTiles;
            _intermediateSurfacePixels = other._intermediateSurfacePixels;
            _filterPixelWork = other._filterPixelWork;
            _filterRefinementWork = other._filterRefinementWork;
            _embeddedRasterBytes = other._embeddedRasterBytes;
            _foreignObjectRenderCalls = other._foreignObjectRenderCalls;
            _foreignObjectSourceCharacters = other._foreignObjectSourceCharacters;
            _foreignObjectSerializedCharacters = other._foreignObjectSerializedCharacters;
            _foreignObjectPixels = other._foreignObjectPixels;
            _markerScenePixels = other._markerScenePixels;
            _textPieces = other._textPieces;
        }

        internal SvgElementReferenceRegistry(
            SvgDefinitionRegistry definitions,
            OfficeSvgForeignObjectRenderer? foreignObjectRenderer = null,
            Action<string, string?, OfficeFontFaceDescriptor>? fontTextUsageObserver = null,
            System.Threading.CancellationToken cancellationToken = default) {
            _definitions = definitions;
            ForeignObjectRenderer = foreignObjectRenderer;
            FontTextUsageObserver = fontTextUsageObserver;
            CancellationToken = cancellationToken;
        }

        internal OfficeSvgForeignObjectRenderer? ForeignObjectRenderer { get; }
        internal System.Threading.CancellationToken CancellationToken { get; }
        internal Action<string, string?, OfficeFontFaceDescriptor>? FontTextUsageObserver { get; }

        internal XNamespace NativeNamespace => _definitions.NativeNamespace;

        internal bool CanChargeTextCharacters(int count) =>
            count >= 0 && count <= MaximumExpandedTextCharacters - _expandedTextCharacters;

        internal bool TryChargeTextCharacters(int count) {
            if (!CanChargeTextCharacters(count)) return false;
            _expandedTextCharacters += count;
            return true;
        }

        internal bool TryChargePatternStrokeOperation() {
            if (_patternStrokeOperations >= MaximumPatternStrokeCommands) return false;
            _patternStrokeOperations++;
            return true;
        }

        internal long NestedPatternTiles => _nestedPatternTiles;

        /// <summary>
        /// Charges the tiles that a pattern with other patterns inside its tile paints to one budget for the document.
        /// They include those charged since <paramref name="chargedBefore"/> for the patterns inside the tile.
        /// </summary>
        internal bool TryChargeNestedPatternTiles(long chargedBefore, long tiles, long nestedTiles) {
            // A tile only holds nested patterns that were charged themselves, or a flat one, so neither factor is large.
            long painted = tiles * (1L + nestedTiles);
            if (painted > MaximumNestedPatternTiles - chargedBefore) return false;
            _nestedPatternTiles = chargedBefore + painted;
            return true;
        }

        /// <summary>Charges further copies of content that was charged with <paramref name="contentTiles"/> tiles.</summary>
        internal bool TryChargeNestedPatternTileCopies(long contentTiles, int copies) {
            long tiles = contentTiles * copies;
            if (tiles > MaximumNestedPatternTiles - _nestedPatternTiles) return false;
            _nestedPatternTiles += tiles;
            return true;
        }

        internal bool TryChargeNestedViewport(double width, double height, double sceneWidth, double sceneHeight) {
            // The viewBox scene can be much larger than its displayed viewport.
            // Raster rendering retains that full scene before fitting. The clipped
            // group draws into its parent without another viewport-sized surface.
            return TryChargeIntermediatePixels(width * height + sceneWidth * sceneHeight);
        }

        internal bool TryChargeNestedViewportExpansion(double extraPixels) {
            return TryChargeIntermediateSurfaceExpansion(extraPixels);
        }

        internal bool TryChargeIntermediateSurfaceExpansion(double extraPixels) {
            return !double.IsNaN(extraPixels) && !double.IsInfinity(extraPixels)
                && (extraPixels <= 0D || TryChargeIntermediatePixels(extraPixels));
        }

        internal bool TryChargeIntermediateSurface(double width, double height, int surfaces = 1) =>
            TryChargeIntermediatePixels(width * height * surfaces);

        // Float RGBA buffers use four times the bytes of an ordinary RGBA surface.
        // Charge every result and temporary before allocation, and repeated filter work
        // cumulatively across the same SVG document. A finer grid may take only a part of what remains.
        internal bool TryChargeFilterGraph(double pixels, int surfaces, int retainedSurfaces, double work, bool refined) {
            if (double.IsNaN(work) || double.IsInfinity(work) || work < 0D ||
                (refined ? pixels * surfaces * 2D > MaximumIntermediateSurfacePixels - _intermediateSurfacePixels || work * 4D > MaximumFilterRefinementWork - _filterRefinementWork
                    : work > MaximumIntermediateSurfacePixels - _filterPixelWork) ||
                !TryChargeIntermediatePixels(pixels * surfaces)) return false;
            // The steps release their buffers before the next filter; only the finished picture stays.
            _intermediateSurfacePixels -= pixels * (surfaces - retainedSurfaces);
            if (refined) _filterRefinementWork += work;
            else _filterPixelWork += work;
            return true;
        }

        /// <summary>How many filters around the current element are applied after it is drawn.</summary>
        internal int EnclosingFilters { get; set; }

        /// <summary>The font defaults of the caller, which also apply to SVG images inside the document.</summary>
        internal string DefaultFontFamily { get; set; } = "Arial";
        internal OfficeFontFaceCollection? CallerFonts { get; set; }

        /// <summary>Pixels of the picture at its own size per unit of the drawing.</summary>
        internal double PixelScale { get; set; } = 1D;

        internal bool TryChargeEffectSurfaces(double width, double height, bool hasSoftMask) =>
            TryChargeIntermediateSurface(width, height, hasSoftMask ? 4 : 1);

        internal bool TryChargeEmbeddedImage(double canvasWidth, double canvasHeight,
            int imageWidth, int imageHeight, double opacity) =>
            TryChargeIntermediatePixels(canvasWidth * canvasHeight +
                (double)imageWidth * imageHeight * (opacity < 1D ? 2D : 1D));

        internal bool TryChargePatternSurfaces(double canvasWidth, double canvasHeight,
            double tileWidth, double tileHeight) =>
            TryChargeIntermediatePixels(canvasWidth * canvasHeight * 2D +
                Math.Ceiling(tileWidth) * Math.Ceiling(tileHeight));

        private bool TryChargeIntermediatePixels(double pixels) {
            // Full-size effect, image, viewport, and symbol layers all reach the
            // raster renderer; count their retained surfaces in one document budget.
            if (double.IsNaN(pixels) || double.IsInfinity(pixels) || pixels < 0D
                || pixels > MaximumIntermediateSurfacePixels - _intermediateSurfacePixels) return false;
            _intermediateSurfacePixels += pixels;
            return true;
        }

        internal bool TryGetEmbeddedRaster(XAttribute source, out byte[] bytes, out string contentType, out OfficeImageInfo info) {
            if (_embeddedRasters.TryGetValue(source, out var cached)) {
                bytes = cached.Bytes;
                contentType = cached.ContentType;
                info = cached.Info;
                return true;
            }
            bytes = Array.Empty<byte>();
            contentType = string.Empty;
            info = null!;
            return false;
        }

        internal bool TryCacheEmbeddedRaster(XAttribute source, byte[] bytes, string contentType, OfficeImageInfo info) {
            if (bytes.Length > MaximumEmbeddedRasterBytes - _embeddedRasterBytes) return false;
            _embeddedRasterBytes += bytes.Length;
            _embeddedRasters.Add(source, (bytes, contentType, info));
            return true;
        }

        internal bool TryGetForeignObject(XElement element, double width, double height,
            out OfficeDrawing drawing, out int elements, out double nestedPixels) {
            if (_foreignObjects.TryGetValue((element, width, height), out var cached)) {
                drawing = cached.Drawing;
                elements = cached.Elements;
                nestedPixels = cached.NestedPixels;
                return true;
            }
            drawing = null!;
            elements = 0;
            nestedPixels = 0D;
            return false;
        }

        internal bool HasForeignObjectContent(XElement element) {
            if (_foreignObjectHasContent.TryGetValue(element, out bool hasContent)) return hasContent;
            hasContent = element.Nodes().Any(node => node is XElement || node is XText text && !string.IsNullOrWhiteSpace(text.Value));
            _foreignObjectHasContent[element] = hasContent;
            return hasContent;
        }

        internal bool TryReserveForeignObject(XElement element, double width, double height) {
            double pixels = width * height;
            if (_foreignObjectRenderCalls >= MaximumForeignObjectRenderCalls
                || double.IsNaN(pixels) || double.IsInfinity(pixels) || pixels < 0D
                || pixels > MaximumForeignObjectPixels - _foreignObjectPixels) return false;
            long characters = 0;
            foreach (XElement node in element.DescendantsAndSelf()) {
                characters += node.Name.LocalName.Length + 4;
                foreach (XAttribute attribute in node.Attributes()) characters += attribute.Name.LocalName.Length + attribute.Value.Length + 4;
                foreach (XText text in node.Nodes().OfType<XText>()) characters += text.Value.Length;
                if (characters > MaximumForeignObjectSourceCharacters - _foreignObjectSourceCharacters) return false;
            }
            _foreignObjectRenderCalls++;
            _foreignObjectSourceCharacters += characters;
            _foreignObjectPixels += pixels;
            return true;
        }

        internal void CacheForeignObject(XElement element, double width, double height,
            OfficeDrawing drawing, int elements, double nestedPixels) =>
            _foreignObjects[(element, width, height)] = (drawing, elements, nestedPixels);

        internal bool TryChargeForeignObjectPlacement(double drawingWidth, double drawingHeight, double nestedPixels) {
            // Every placement renders its cached nested scene and outer effect surface.
            return TryChargeIntermediatePixels(drawingWidth * drawingHeight + nestedPixels);
        }

        internal bool TryChargeSerializedForeignObject(int characters) {
            if (characters < 0 || characters > MaximumForeignObjectSourceCharacters - _foreignObjectSerializedCharacters) return false;
            _foreignObjectSerializedCharacters += characters;
            return true;
        }

        internal bool TryChargeMarkerScene(double width, double height) {
            double pixels = width * height;
            if (double.IsNaN(pixels) || double.IsInfinity(pixels) || pixels <= 0D
                || pixels > MaximumMarkerScenePixels - _markerScenePixels
                || pixels > MaximumIntermediateSurfacePixels - _intermediateSurfacePixels) return false;
            _markerScenePixels += pixels;
            _intermediateSurfacePixels += pixels;
            return true;
        }

        internal (double IntermediatePixels, double MarkerPixels, long NestedPatternTiles) CaptureSurfaceBudget() =>
            (_intermediateSurfacePixels, _markerScenePixels, _nestedPatternTiles);

        internal void RestoreSurfaceBudget((double IntermediatePixels, double MarkerPixels, long NestedPatternTiles) budget) {
            _intermediateSurfacePixels = budget.IntermediatePixels;
            _markerScenePixels = budget.MarkerPixels;
            _nestedPatternTiles = budget.NestedPatternTiles;
        }

        /// <summary>The patterns whose tiles are being drawn.</summary>
        internal HashSet<XElement> ActivePatterns { get; } = new HashSet<XElement>();

        private readonly Dictionary<XElement, ((double Width, double Height) Viewport, List<(XElement Element, string Name, string? Value)> Authored)> _contentViewports = new();

        /// <summary>
        /// Writes the percentages inside a shared definition as lengths of the viewport that is drawn now. Another viewport starts
        /// from the authored values again, and none leaves them as they are.
        /// </summary>
        internal void UseContentViewport(XElement content, (double Width, double Height)? viewport) {
            if (_contentViewports.TryGetValue(content, out var used)) {
                if (viewport.HasValue && used.Viewport == viewport.Value) return;
                foreach ((XElement element, string name, string? value) in used.Authored) element.SetAttributeValue(name, value);
                _contentViewports.Remove(content);
            }
            if (viewport is not { } size) return;
            var authored = new List<(XElement Element, string Name, string? Value)>();
            ResolveSvgViewPercentages(content, size.Width, size.Height, 0, authored);
            _contentViewports.Add(content, (size, authored));
        }

        /// <summary>The view box of the document.</summary>
        internal (double Width, double Height)? RootViewport { get; set; }

        /// <summary>The size that percentages inside the pattern being drawn refer to, if there is one.</summary>
        internal (double Width, double Height)? PatternViewport { get; set; }

        /// <summary>True when an element blends with what lies behind it.</summary>
        internal bool UsesBlending { get; set; }

        internal bool TryEnter(XElement use, out string id, out XElement? target) {
            return TryEnterDetailed(use, out id, out target) == SvgElementReferenceEntryResult.Entered;
        }

        internal SvgElementReferenceEntryResult TryEnterDetailed(XElement use, out string id, out XElement? target) {
            return TryEnterDetailed(use, expectedTargetName: null, out id, out target);
        }

        internal SvgElementReferenceEntryResult TryEnterDetailed(
            XElement use,
            string? expectedTargetName,
            out string id,
            out XElement? target) {
            id = string.Empty;
            target = null;
            XAttribute[] hrefAttributes = use.Attributes()
                .Where(attribute => attribute.Name.LocalName.Equals("href", StringComparison.Ordinal) &&
                    (attribute.Name.NamespaceName.Length == 0 ||
                     attribute.Name.NamespaceName.Equals("http://www.w3.org/1999/xlink", StringComparison.Ordinal)))
                // The plain attribute wins over the older one of XLink.
                .OrderBy(attribute => attribute.Name.NamespaceName.Length)
                .Take(1)
                .ToArray();
            if (hrefAttributes.Length != 1
                || !TryReadLocalElementReference(hrefAttributes[0].Value, out id)
                || !_definitions.TryGetUnique(id, out target)
                || (expectedTargetName != null
                    && !target!.Name.LocalName.Equals(expectedTargetName, StringComparison.OrdinalIgnoreCase))) {
                return SvgElementReferenceEntryResult.Invalid;
            }
            if (_activeIds.Contains(id)) return SvgElementReferenceEntryResult.Cycle;
            if (_activeIds.Count >= MaximumElementReferenceDepth) return SvgElementReferenceEntryResult.DepthExceeded;
            _activeIds.Add(id);
            return SvgElementReferenceEntryResult.Entered;
        }

        /// <summary>Counts the pieces that text is cut into because its direction or font changes, over the whole document.</summary>
        internal bool TryChargeTextPieces(int count) {
            if (count > MaximumTextRuns * 16 - _textPieces) return false;
            _textPieces += count;
            return true;
        }

        private int _textPieces;

        /// <summary>The font file for the shared shaper, copied at most once per font and document.</summary>
        internal byte[] FontDataForShaping(IOfficeFontProgram program) {
            if (program is OfficeTrueTypeFont trueType) return trueType.FontDataForShaping;
            if (!_shapingFonts.TryGetValue(program, out byte[]? data)) _shapingFonts[program] = data = program.GetFontDataForShaping();
            return data;
        }

        internal void Exit(string id) {
            if (id.Length > 0) _activeIds.Remove(id);
        }

        internal bool TryEnterLocal(string? value, out string id, out XElement? target) {
            return TryEnterLocalDetailed(value, out id, out target) == SvgElementReferenceEntryResult.Entered;
        }

        /// <summary>Whether a value names an element of this document that is not there or is of another kind.</summary>
        internal bool IsMissingLocal(string? value, string expectedTargetName) =>
            TryReadLocalUrlReference(value, out string id) && !_definitions.IsAmbiguous(id)
            && (!_definitions.TryGetUnique(id, out XElement? target) || !target!.Name.LocalName.Equals(expectedTargetName, StringComparison.Ordinal));

        internal SvgElementReferenceEntryResult TryEnterLocalDetailed(string? value, out string id, out XElement? target) {
            return TryEnterLocalDetailed(value, expectedTargetName: null, out id, out target);
        }

        internal SvgElementReferenceEntryResult TryEnterLocalDetailed(
            string? value,
            string? expectedTargetName,
            out string id,
            out XElement? target) {
            id = string.Empty;
            target = null;
            if (!TryReadLocalUrlReference(value, out id)
                || !_definitions.TryGetUnique(id, out target)
                || (expectedTargetName != null
                    && !target!.Name.LocalName.Equals(expectedTargetName, StringComparison.OrdinalIgnoreCase))) {
                return SvgElementReferenceEntryResult.Invalid;
            }
            if (_activeIds.Contains(id)) return SvgElementReferenceEntryResult.Cycle;
            if (_activeIds.Count >= MaximumElementReferenceDepth) return SvgElementReferenceEntryResult.DepthExceeded;
            _activeIds.Add(id);
            return SvgElementReferenceEntryResult.Entered;
        }
    }

    /// <summary>Reads the id that a reference such as <c>#icon</c> names.</summary>
    internal static bool TryReadLocalElementReference(string text, out string id) {
        id = string.Empty;
        string normalized = TrimSvgCssWhitespace(text);
        if (normalized.Length < 2 || normalized[0] != '#') return false;
        string encodedId = normalized.Substring(1);
        if (encodedId.Length == 0 || encodedId.IndexOfAny(new[] { ' ', '\t', '\r', '\n', '#', '(', ')' }) >= 0) return false;
        try {
            id = Uri.UnescapeDataString(encodedId);
        } catch (UriFormatException) {
            return false;
        }
        return id.Length > 0;
    }

    /// <summary>Reads the id that a reference such as <c>url(#fill)</c> names.</summary>
    internal static bool TryReadLocalUrlReference(string? text, out string id) {
        id = string.Empty;
        if (string.IsNullOrWhiteSpace(text)) return false;
        if (!TryReadSvgLocalUrlReference(text!, out string reference)) return false;
        return TryReadLocalElementReference(reference, out id);
    }
}
