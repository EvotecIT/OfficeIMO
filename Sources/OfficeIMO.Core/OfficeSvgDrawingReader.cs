using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

/// <summary>
/// Reads a bounded subset of SVG into the shared dependency-free drawing scene.
/// </summary>
public static partial class OfficeSvgDrawingReader {
    private const int MaxInputBytes = 32 * 1024 * 1024;
    private const int MaximumSvgNestingDepth = 64;
    internal const int MaximumSvgPathCommands = 250000;
    private const int MaximumPatternStrokeCommands = 20000;
    private const double MaximumSvgTransformCoefficient = 1024D;
    private const double MaximumSvgTransformOffset = 1000000D;

    /// <summary>Attempts to interpret supported SVG vector primitives as a shared drawing.</summary>
    /// <remarks>
    /// Elements and declarations outside the supported subset are omitted or drawn with a fallback; the import still succeeds
    /// and <see cref="OfficeDrawing.UnsupportedSvgFeatureCount"/> reports how many there were.
    /// Returns <see langword="false"/> for malformed input or input outside the configured limits.
    /// </remarks>
    /// <param name="bytes">UTF-8 SVG markup.</param>
    /// <param name="drawing">The imported drawing on success, otherwise null.</param>
    /// <param name="options">Import limits, fonts, and viewport settings.</param>
    /// <param name="cancellationToken">Cancels import and managed filter processing.</param>
    public static bool TryRead(byte[]? bytes, out OfficeDrawing? drawing, OfficeSvgDrawingReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        TryReadCore(bytes, OfficeSvgDrawingReaderOptions.WithCancellation(options, cancellationToken), allowUnresolvedViewport: false, out drawing, out _);

    // Engines read the number of elements or declarations that required omission or fallback.
    internal static bool TryRead(
        byte[]? bytes,
        OfficeSvgDrawingReaderOptions? options,
        out OfficeDrawing? drawing,
        out int unsupportedFeatureCount) =>
        TryReadCore(bytes, options, allowUnresolvedViewport: false, out drawing, out unsupportedFeatureCount);

    private static bool TryReadCore(
        byte[]? bytes,
        OfficeSvgDrawingReaderOptions? options,
        bool allowUnresolvedViewport,
        out OfficeDrawing? drawing,
        out int unsupportedFeatureCount,
        SvgContainedWork? container = null) {
        drawing = null;
        unsupportedFeatureCount = 0;
        options?.CancellationToken.ThrowIfCancellationRequested();
        int maximumGeometryCommands = options?.MaxGeometryCommands ?? MaximumSvgPathCommands;
        if (maximumGeometryCommands < 1 || maximumGeometryCommands > (options?.MaxGeneratedInputBytes is null ? 1000000 : OfficeSvgDrawingReaderOptions.MaxGeneratedGeometryCommands)) return false;
        if (!TryResolveDefaultFontFamily(options, out string defaultFontFamily)) return false;
        if (!TryReadBoundedDocument(
                bytes,
                options,
                allowUnresolvedViewport,
                options?.MaxGeneratedInputBytes ?? MaxInputBytes,
                out XElement root,
                out int maximumElements,
                out double maximumViewportDimension,
                out double maximumViewportPixels,
                out double viewX,
                out double viewY,
                out double viewWidth,
                out double viewHeight,
                out double viewportWidth,
                out double viewportHeight)) return false;
        // Malformed shapes remain a tolerant-import concern, but complete geometry in definitions
        // still belongs to the document-wide hard budget even when it is not painted directly.
        if (ExceedsSvgElementNestingLimit(root) || ExceedsValidSvgDocumentPathCommandLimit(root, maximumGeometryCommands)) return false;

        SvgElementReferenceRegistry? references = null;
        int visited = container?.Visited ?? 0;
        int pathCommands = container?.PathCommands ?? 0;
        double scaledViewWidth = 0D, scaledViewHeight = 0D;
        try {
            // A viewBox larger than the limits is drawn at the size of its viewport instead.
            double viewScale = 1D;
            double authoredDiagonal = NormalizedSvgDiagonal(viewWidth, viewHeight);
            if (!IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels)) {
                (scaledViewWidth, scaledViewHeight) = (viewWidth, viewHeight);
                viewScale = Math.Min(viewportWidth / viewWidth, viewportHeight / viewHeight);
                viewWidth *= viewScale;
                viewHeight *= viewScale;
                if (!IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels)) return false;
            }
            var scene = new OfficeDrawing(viewWidth, viewHeight);
            scene.Fonts.AddRange(options?.Fonts);
            SvgFontBudget fontBudget = container?.References.FontBudget ?? new SvgFontBudget();
            ApplySvgStylesheets(root, scene.Fonts, ref unsupportedFeatureCount, options?.CancellationToken ?? default, mediaWidth: viewportWidth, mediaHeight: viewportHeight, fontBudget: fontBudget, contained: container != null);
            if (viewScale != 1D) ResolveSvgViewPercentages(root, scaledViewWidth, scaledViewHeight, 0);
            bool pathCommandLimitExceeded = false;
            SvgDefinitionRegistry definitions = SvgDefinitionRegistry.Create(root, useFirstDuplicate: true);
            var paintServers = new SvgPaintServerRegistry(definitions, defaultFontFamily, options?.UseFirstRadialIntersection == true) {
                ViewDiagonal = authoredDiagonal
            };
            references = new SvgElementReferenceRegistry(definitions, options?.ForeignObjectRenderer, options?.FontTextUsageObserver,
                options?.CancellationToken ?? default) {
                MaxGeometryCommands = maximumGeometryCommands,
                RetainSourceElementIds = options?.RetainSourceElementIds == true,
                DefaultFontFamily = defaultFontFamily,
                CallerFonts = options?.Fonts,
                FontBudget = fontBudget,
                RootViewport = (viewWidth, viewHeight),
                PixelScale = Math.Max(0.01D, Math.Min(viewportWidth / viewWidth, viewportHeight / viewHeight))
            };
            if (container != null) references.ContinueBudgets(container.References);
            bool fitsRootViewport = Math.Abs(viewportWidth - viewWidth) < 0.000001D &&
                Math.Abs(viewportHeight - viewHeight) < 0.000001D;
            // Fitting a viewBox retains its full scene as an effect surface alongside
            // every child surface, even when the displayed viewport is tiny.
            if (!fitsRootViewport && !references.TryChargeIntermediateSurface(viewWidth, viewHeight)) return false;
            SvgPaintContext rootDefaults = SvgPaintContext.CreateDefault(defaultFontFamily);
            rootDefaults.DashPercentageReference = authoredDiagonal;
            rootDefaults.RootFontSize = paintServers.InitialFontSize = options?.RootFontSize ?? rootDefaults.RootFontSize;
            var context = ResolvePaintContext(root, rootDefaults, paintServers, ref unsupportedFeatureCount);
            context.RootFontSize = paintServers.RootFontSize = options?.RootFontSize ?? context.FontSize;
            OfficeTransform rootTransform = ResolveRootTransform(root, viewScale == 1D ? OfficeTransform.Identity : OfficeTransform.Scale(viewScale, viewScale),
                viewWidth, viewHeight, viewportWidth, viewportHeight, ref unsupportedFeatureCount);
            double rootOpacity = context.Opacity;
            context.Opacity = 1D;
            bool rootHasEffects = TryResolveSvgEffects(
                root,
                scene.Width,
                scene.Height,
                scene.Fonts,
                context,
                paintServers,
                references,
                rootTransform,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                0,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupportedFeatureCount,
                out OfficeBlendMode rootBlendMode,
                out OfficeDrawingSoftMask? rootSoftMask,
                out bool rootObjectMask,
                out SvgFilterEffect? rootFilterEffect);
            if (rootObjectMask) unsupportedFeatureCount++;
            rootHasEffects |= rootOpacity < 1D;
            if (rootHasEffects && !references.TryChargeEffectSurfaces(viewWidth, viewHeight, rootSoftMask != null)) {
                return false;
            }
            long chargedTiles = references.NestedPatternTiles;
            OfficeDrawing rootContent = rootHasEffects ? new OfficeDrawing(viewWidth, viewHeight) : scene;
            rootContent.Fonts.AddRange(scene.Fonts);
            if (rootFilterEffect != null) references.EnclosingFilters++;
            AddChildren(root, rootContent, context, paintServers, references, rootTransform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, 0,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupportedFeatureCount);
            if (rootFilterEffect != null) references.EnclosingFilters--;
            if (rootHasEffects) {
                TryApplySvgFilter(rootContent, rootFilterEffect, references, references.NestedPatternTiles - chargedTiles, rootTransform, maximumElements, ref visited, ref unsupportedFeatureCount, out rootContent);
                scene.AddEffectDrawing(rootContent, OfficeTransform.Identity, rootBlendMode, rootSoftMask, rootOpacity);
            }
            if (!rootHasEffects && references.UsesBlending && references.TryChargeEffectSurfaces(viewWidth, viewHeight, hasSoftMask: false)) {
                // Blending stays inside the picture, without the page behind it.
                var isolated = new OfficeDrawing(viewWidth, viewHeight);
                isolated.Fonts.AddRange(scene.Fonts);
                isolated.AddEffectDrawing(scene, OfficeTransform.Identity);
                scene = isolated;
            }
            string? rootClip = ReadPresentationProperty(root, "clip-path");
            if (!string.IsNullOrWhiteSpace(rootClip) && !rootClip!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) {
                if (TryApplySvgClip(scene, rootClip!, references, paintServers, rootTransform, viewX, viewY,
                        maximumElements, maximumViewportDimension, maximumViewportPixels, 0, ref visited, ref pathCommands, ref pathCommandLimitExceeded,
                        ref unsupportedFeatureCount, out OfficeDrawing? clippedRoot)) scene = clippedRoot!;
                else unsupportedFeatureCount++;
            }
            if (visited > maximumElements || pathCommandLimitExceeded) return false;
            if (fitsRootViewport) {
                if (HasNewlyRetainedSvgGeometry(scene) ||
                    HasOverflowingLocalGeometry(scene, OfficeTransform.Identity, scene.Width, scene.Height, includeShapes: false)) {
                    var clipped = new OfficeDrawing(viewportWidth, viewportHeight);
                    clipped.Fonts.AddRange(scene.Fonts);
                    drawing = clipped.AddClippedDrawing(scene, 0D, 0D, OfficeClipPath.Rectangle(viewportWidth, viewportHeight));
                } else {
                    drawing = scene;
                }
            } else {
                if (!TryParsePreserveAspectRatio(root.Attribute("preserveAspectRatio")?.Value, out SvgAspectAlignment alignment, out bool slice)) {
                    alignment = SvgAspectAlignment.XMidYMid;
                    slice = false;
                    unsupportedFeatureCount++;
                }
                OfficeDrawing viewport = FitSvgViewport(scene, viewportWidth, viewportHeight,
                    ResolveViewportTransform(viewWidth, viewHeight, viewportWidth, viewportHeight, alignment, slice),
                    maximumViewportDimension, maximumViewportPixels, ref unsupportedFeatureCount,
                    out double additionalSurfacePixels);
                if (!references.TryChargeNestedViewportExpansion(additionalSurfacePixels)) return false;
                var clipped = new OfficeDrawing(viewportWidth, viewportHeight);
                clipped.Fonts.AddRange(viewport.Fonts);
                drawing = clipped.AddClippedDrawing(viewport, 0D, 0D, OfficeClipPath.Rectangle(viewportWidth, viewportHeight));
            }
            if (references.RetainSourceElementIds && root.Attribute("id")?.Value is string rootId && rootId.Length != 0) {
                foreach (var element in drawing.Elements) element.RetainSourceElementId(rootId);
            }
            if (TryReadRootBackground(root, context.Color, out OfficeColor background)) {
                var page = new OfficeDrawing(viewportWidth, viewportHeight);
                page.Fonts.AddRange(drawing.Fonts);
                OfficeShape backdrop = OfficeShape.Rectangle(viewportWidth, viewportHeight);
                backdrop.FillColor = background;
                backdrop.StrokeColor = null;
                page.AddShape(backdrop, 0D, 0D);
                page.AddDrawing(drawing, 0D, 0D);
                drawing = page;
            }
            drawing.UnsupportedSvgFeatureCount = unsupportedFeatureCount;
            return IsSupportedSvgViewport(viewportWidth, viewportHeight, maximumViewportDimension, maximumViewportPixels);
        } catch (XmlException) {
            return false;
        } catch (Exception exception) when (exception is InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch }) {
            return false;
        } catch (ArgumentException) {
            return false;
        } finally {
            // The document that shows this one also pays for work that ended early.
            if (container != null) {
                container.Visited = visited;
                container.PathCommands = pathCommands;
                if (references != null) container.References.CopyBudgets(references);
            }
        }
    }

    /// <summary>The CSS background colour of the root element, which a browser paints over the whole picture.</summary>
    private static bool TryReadRootBackground(XElement root, OfficeColor currentColor, out OfficeColor color) {
        color = default;
        foreach (SvgCssDeclaration declaration in ParseSvgCssDeclarations(root.Attribute("style")?.Value)) {
            if (declaration.Name != "background-color") continue;
            if (declaration.Value.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) color = currentColor;
            else if (!OfficeColor.TryParse(declaration.Value, OfficeColorSyntax.Css, out color)) color = default;
        }
        return color.A > 0;
    }

    private static bool TryResolveDefaultFontFamily(OfficeSvgDrawingReaderOptions? options, out string fontFamily) {
        fontFamily = options?.DefaultFontFamily ?? "Arial";
        return !string.IsNullOrWhiteSpace(fontFamily) && fontFamily.Length <= 1024;
    }

    /// <summary>
    /// Returns whether an SVG payload is well formed and stays within the supplied parser and viewport safety limits,
    /// regardless of whether every valid SVG shape can be imported into an <see cref="OfficeDrawing"/>.
    /// </summary>
    /// <param name="bytes">UTF-8 SVG markup.</param>
    /// <param name="options">Parser and viewport limits.</param>
    /// <param name="cancellationToken">Cancels parsing.</param>
    public static bool IsWithinSafetyLimits(byte[]? bytes, OfficeSvgDrawingReaderOptions? options = null, CancellationToken cancellationToken = default) {
        options = OfficeSvgDrawingReaderOptions.WithCancellation(options, cancellationToken);
        if (!TryReadBoundedDocument(
                bytes,
                options,
                allowUnresolvedViewport: true,
                maximumCharactersInDocument: MaxInputBytes,
                out XElement root,
                out int maximumElements,
                out double maximumViewportDimension,
                out double maximumViewportPixels,
                out double viewX,
                out double viewY,
                out double viewWidth,
                out double viewHeight,
                out double viewportWidth,
                out double viewportHeight)) return false;

        return !ExceedsSvgElementNestingLimit(root) &&
               !ExceedsSvgDocumentPathCommandLimit(root) &&
               !ExceedsSvgRenderedExpansionLimits(root, maximumElements, maximumViewportDimension, maximumViewportPixels,
                   viewX, viewY, viewWidth, viewHeight, viewportWidth, viewportHeight);
    }

    private static bool TryReadBoundedDocument(
        byte[]? bytes,
        OfficeSvgDrawingReaderOptions? options,
        bool allowUnresolvedViewport,
        long maximumCharactersInDocument,
        out XElement root,
        out int maximumElements,
        out double maximumViewportDimension,
        out double maximumViewportPixels,
        out double viewX,
        out double viewY,
        out double viewWidth,
        out double viewHeight,
        out double viewportWidth,
        out double viewportHeight) {
        root = null!;
        maximumElements = options?.MaxElements ?? OfficeSvgDrawingReaderOptions.DefaultMaxElements;
        maximumViewportDimension = options?.MaxViewportDimension ?? OfficeSvgDrawingReaderOptions.DefaultMaxViewportDimension;
        maximumViewportPixels = options?.MaxViewportPixels ?? OfficeSvgDrawingReaderOptions.DefaultMaxViewportPixels;
        viewX = viewY = viewWidth = viewHeight = viewportWidth = viewportHeight = 0D;
        if (bytes == null || bytes.Length == 0 || bytes.Length > (options?.MaxGeneratedInputBytes ?? MaxInputBytes) || maximumCharactersInDocument <= 0L) return false;
        if (maximumElements <= 0 || maximumElements > OfficeSvgDrawingReaderOptions.MaxAllowedElements) return false;
        if (maximumViewportDimension <= 0D || maximumViewportDimension > OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension ||
            maximumViewportPixels <= 0D || maximumViewportPixels > OfficeSvgDrawingReaderOptions.MaxAllowedViewportPixels) return false;

        try {
            XElement? documentRoot = options?.OperationSourceCache is { } cache && maximumCharactersInDocument == MaxInputBytes
                ? cache.GetRoot(bytes) : ReadSvgRoot(bytes, maximumCharactersInDocument);
            if (documentRoot == null || !string.Equals(documentRoot.Name.LocalName, "svg", StringComparison.OrdinalIgnoreCase)) return false;
            root = documentRoot;
            if (root.Descendants().Take(maximumElements + 1).Count() > maximumElements) return false;
            return TryResolveViewport(bytes, root, maximumViewportDimension, maximumViewportPixels, allowUnresolvedViewport,
                options?.ViewportWidth, options?.ViewportHeight,
                out viewX, out viewY, out viewWidth, out viewHeight,
                out viewportWidth, out viewportHeight);
        } catch (XmlException) {
            return false;
        } catch (OfficeLimitExceededException) {
            return false;
        } catch (InvalidOperationException) {
            return false;
        } catch (ArgumentException) {
            return false;
        }
    }

    private static XElement? ReadSvgRoot(byte[] bytes, long maximumCharactersInDocument) {
        var settings = new XmlReaderSettings {
            // Legacy SVG exports commonly declare the SVG 1.1 DTD. Ignore the declaration without resolving it.
            DtdProcessing = DtdProcessing.Ignore,
            XmlResolver = null,
            MaxCharactersInDocument = maximumCharactersInDocument
        };
        using var stream = new MemoryStream(bytes, writable: false);
        using XmlReader reader = XmlReader.Create(stream, settings);
        return XDocument.Load(OfficeXmlLimitingReader.Create(reader, "SVG"), LoadOptions.None).Root;
    }

    internal sealed class SourceCache {
        private readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], XElement> _roots = new();

        // The SVG painter applies styles and annotations to its working XML.
        internal XElement GetRoot(byte[] bytes) => new XElement(_roots.GetValue(bytes, static data => {
            XElement? root = ReadSvgRoot(data, MaxInputBytes);
            if (root == null || ExceedsSvgElementNestingLimit(root))
                throw new XmlException("The SVG is missing its root element or exceeds the supported nesting depth.");
            return root;
        }));
    }

    private static bool TryResolveViewport(
        byte[] bytes,
        XElement root,
        double maximumViewportDimension,
        double maximumViewportPixels,
        bool allowUnresolvedViewport,
        double? hostViewportWidth,
        double? hostViewportHeight,
        out double viewX,
        out double viewY,
        out double viewWidth,
        out double viewHeight,
        out double viewportWidth,
        out double viewportHeight) {
        viewX = viewY = 0D;
        viewWidth = viewHeight = viewportWidth = viewportHeight = 0D;
        if (hostViewportWidth.HasValue != hostViewportHeight.HasValue) return false;
        bool hasHostViewport = hostViewportWidth.HasValue;
        if (hasHostViewport && !IsSupportedSvgViewport(hostViewportWidth!.Value, hostViewportHeight!.Value,
                maximumViewportDimension, maximumViewportPixels)) return false;
        // ChartForgeX selects the first XML attribute by case-insensitive local name for
        // raster output dimensions; inline CSS does not override this allocation sink.
        string? widthText = ReadRasterViewportAttribute(root, "width");
        string? heightText = ReadRasterViewportAttribute(root, "height");
        bool hasDeclaredWidth = OfficeImageReader.TryParseSvgLength(widthText, out double declaredWidth);
        bool hasDeclaredHeight = OfficeImageReader.TryParseSvgLength(heightText, out double declaredHeight);
        // A percentage or an unknown value leaves the size to the viewBox, as in a browser.
        if (allowUnresolvedViewport && ((!string.IsNullOrWhiteSpace(widthText) && !hasDeclaredWidth)
            || (!string.IsNullOrWhiteSpace(heightText) && !hasDeclaredHeight))) return false;
        if (IsNotPositiveSvgLength(widthText) || IsNotPositiveSvgLength(heightText)) return false;
        if ((hasDeclaredWidth && (declaredWidth <= 0D || declaredWidth > maximumViewportDimension))
            || (hasDeclaredHeight && (declaredHeight <= 0D || declaredHeight > maximumViewportDimension))) return false;
        if (TryParseNumberList(ReadRasterProjectedAttribute(root, "viewBox"), out IReadOnlyList<double> viewBox)
            && viewBox.Count == 4
            && viewBox[2] > 0D
            && viewBox[3] > 0D) {
            viewX = viewBox[0];
            viewY = viewBox[1];
            viewWidth = viewBox[2];
            viewHeight = viewBox[3];
            viewportWidth = viewWidth;
            viewportHeight = viewHeight;
            if (hasDeclaredWidth) viewportWidth = declaredWidth;
            if (hasDeclaredHeight) viewportHeight = declaredHeight;
            if (hasDeclaredWidth && !hasDeclaredHeight) viewportHeight = declaredWidth * viewHeight / viewWidth;
            if (!hasDeclaredWidth && hasDeclaredHeight) viewportWidth = declaredHeight * viewWidth / viewHeight;
            if (!IsSupportedSvgViewport(viewportWidth, viewportHeight, maximumViewportDimension, maximumViewportPixels)) return false;
            if (hasHostViewport) {
                viewportWidth = hostViewportWidth!.Value;
                viewportHeight = hostViewportHeight!.Value;
            }
            return (!allowUnresolvedViewport && hasDeclaredWidth | hasDeclaredHeight | hasHostViewport && viewWidth < 1E9D && viewHeight < 1E9D
                    || IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels))
                && IsSupportedSvgViewport(viewportWidth, viewportHeight, maximumViewportDimension, maximumViewportPixels);
        }

        if (hasHostViewport) {
            viewWidth = viewportWidth = hostViewportWidth!.Value;
            viewHeight = viewportHeight = hostViewportHeight!.Value;
            return true;
        }

        bool hasIntrinsicWidth = hasDeclaredWidth;
        bool hasIntrinsicHeight = hasDeclaredHeight;
        double intrinsicWidth = declaredWidth;
        double intrinsicHeight = declaredHeight;
        if (hasIntrinsicWidth && hasIntrinsicHeight) {
            viewWidth = viewportWidth = intrinsicWidth;
            viewHeight = viewportHeight = intrinsicHeight;
            return IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels);
        }

        if (!OfficeImageReader.TryIdentify(bytes, ".svg", out OfficeImageInfo info) || info.Width <= 0 || info.Height <= 0) {
            viewWidth = viewportWidth = hasIntrinsicWidth ? intrinsicWidth : 300D;
            viewHeight = viewportHeight = hasIntrinsicHeight ? intrinsicHeight : 150D;
            return IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels);
        }
        viewWidth = viewportWidth = info.Width * 96D / Math.Max(1D, info.DpiX);
        viewHeight = viewportHeight = info.Height * 96D / Math.Max(1D, info.DpiY);
        return IsSupportedSvgViewport(viewWidth, viewHeight, maximumViewportDimension, maximumViewportPixels);
    }

    private static bool IsNotPositiveSvgLength(string? value) => TrySvgLength(value, out double length) && length <= 0D;

    private static string? ReadRasterViewportAttribute(XElement root, string name) =>
        root.Attributes()
            .FirstOrDefault(attribute => attribute.Name.LocalName.Equals(name, StringComparison.OrdinalIgnoreCase))
            ?.Value;

    private static bool IsSupportedSvgViewport(
        double width,
        double height,
        double maximumViewportDimension,
        double maximumViewportPixels) =>
        width > 0D && height > 0D &&
        width <= maximumViewportDimension && height <= maximumViewportDimension &&
        width * height <= maximumViewportPixels;

    private static bool ExceedsSvgElementNestingLimit(XElement root) {
        var pending = new Stack<(XElement Element, int Depth)>();
        foreach (XElement child in root.Elements()) pending.Push((child, 0));
        while (pending.Count > 0) {
            (XElement element, int depth) = pending.Pop();
            if (depth > MaximumSvgNestingDepth) return true;
            foreach (XElement child in element.Elements()) pending.Push((child, depth + 1));
        }
        return false;
    }

    private static bool ExceedsSvgDocumentPathCommandLimit(XElement root) {
        int commandCount = 0;
        foreach (XElement element in root.DescendantsAndSelf()) {
            if (!TryAddSvgGeometryCommands(element, ref commandCount)) return true;
        }
        return false;
    }

    private static bool ExceedsValidSvgDocumentPathCommandLimit(XElement root, int maximumGeometryCommands) {
        int commandCount = 0;
        foreach (XElement element in root.DescendantsAndSelf()) {
            string name = element.Name.LocalName;
            int remaining = maximumGeometryCommands - commandCount;
            if (name.Equals("path", StringComparison.OrdinalIgnoreCase)) {
                bool parsed = OfficeSvgPathDataParser.TryParse(
                    ReadRasterProjectedAttribute(element, "d"),
                    maximumGeometryCommands + 1,
                    out IReadOnlyList<OfficePathCommand> commands,
                    out bool commandLimitExceeded);
                if (commandLimitExceeded) return true;
                if (!parsed) continue;
                if (commands.Count > remaining) return true;
                commandCount += commands.Count;
                continue;
            }

            bool close = name.Equals("polygon", StringComparison.OrdinalIgnoreCase);
            if (!close && !name.Equals("polyline", StringComparison.OrdinalIgnoreCase)) continue;
            bool pointsParsed = TryParseNumberList(
                ReadRasterProjectedAttribute(element, "points"),
                (maximumGeometryCommands + 1) * 2,
                out IReadOnlyList<double> values,
                out bool valueLimitExceeded);
            if (valueLimitExceeded && values.Count >= maximumGeometryCommands * 2) return true;
            if (!pointsParsed) continue;
            int elementCommands = values.Count / 2;
            if (close && values.Count >= 6 && values.Count % 2 == 0) elementCommands++;
            if (elementCommands > remaining) return true;
            commandCount += elementCommands;
        }
        return false;
    }

    private static bool ExceedsSvgRenderedExpansionLimits(
        XElement root,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        double viewX,
        double viewY,
        double viewWidth,
        double viewHeight,
        double viewportWidth,
        double viewportHeight) {
        if (HasPotentialStylesheetRenderedDefinitionReference(root)
            || HasStylesheetRasterGeometryDeclaration(root)
            || HasUnsupportedInlineRasterGeometryDeclaration(root)) return true;
        if (!TryResolveSupportedRasterTransform(
                root,
                OfficeTransform.Identity,
                viewX,
                viewY,
                out OfficeTransform rootTransform)) return true;
        if (!TryResolveRasterPixelScales(
                root,
                viewWidth,
                viewHeight,
                viewportWidth,
                viewportHeight,
                out double pixelScaleX,
                out double pixelScaleY)) return true;
        int commandCount = 0;
        int elementCount = 0;
        var rasterWork = new SvgRasterWorkBudget(maximumViewportDimension, maximumViewportPixels, viewX, viewY,
            viewWidth, viewHeight, viewportWidth, viewportHeight, pixelScaleX, pixelScaleY,
            HasStylesheetNonScalingStrokeDeclaration(root),
            root.Descendants().Any(element => element.Name.LocalName.Equals("svg", StringComparison.OrdinalIgnoreCase)
                || (element.Name.LocalName.Equals("symbol", StringComparison.OrdinalIgnoreCase)
                    && (ReadRasterProjectedAttribute(element, "viewBox") is not null
                        || element.Descendants().Any(child => child.Name.LocalName.Equals("use", StringComparison.OrdinalIgnoreCase))))));
        var references = new SvgElementReferenceRegistry(SvgDefinitionRegistry.Create(root, useProjectedIds: true));
        string? fill = ResolveInheritedSvgPaint(root, "fill", inherited: null);
        string? stroke = ResolveInheritedSvgPaint(root, "stroke", inherited: null);
        if (!TryResolveRasterStrokeStyle(root, SvgRasterStrokeStyle.Default, out SvgRasterStrokeStyle strokeStyle)) return true;
        if (!TryResolveRasterTextStyle(root, SvgRasterTextStyle.Default, out SvgRasterTextStyle textStyle)) return true;
        string? marker = ResolveInheritedSvgPaint(root, "marker", inherited: null);
        string? markerStart = ResolveInheritedSvgPaint(root, "marker-start", marker);
        string? markerMid = ResolveInheritedSvgPaint(root, "marker-mid", marker);
        string? markerEnd = ResolveInheritedSvgPaint(root, "marker-end", marker);
        foreach (string propertyName in RenderedSvgLocalReferenceProperties) {
            if (!TryAddRenderedSvgLocalReference(
                    ReadRasterPresentationProperty(root, propertyName),
                    propertyName,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    rootTransform,
                    viewX,
                    viewY,
                    rasterWork)) return true;
        }
        foreach (XElement child in root.Elements()) {
            if (!TryAddRenderedSvgExpansion(
                    child,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    rootTransform,
                    viewX,
                    viewY,
                    rasterWork,
                    fill,
                    stroke,
                    markerStart,
                    markerMid,
                    markerEnd,
                    strokeStyle,
                    textStyle)) return true;
        }
        return false;
    }

    private static bool HasPotentialStylesheetRenderedDefinitionReference(XElement root) {
        var expandedDefinitionIds = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement element in root.Descendants()) {
            string name = element.Name.LocalName;
            bool isExpandedDefinition = name.Equals("pattern", StringComparison.OrdinalIgnoreCase)
                || name.Equals("mask", StringComparison.OrdinalIgnoreCase)
                || name.Equals("clipPath", StringComparison.OrdinalIgnoreCase)
                || name.Equals("filter", StringComparison.OrdinalIgnoreCase)
                || name.Equals("marker", StringComparison.OrdinalIgnoreCase)
                || name.Equals("linearGradient", StringComparison.OrdinalIgnoreCase)
                || name.Equals("radialGradient", StringComparison.OrdinalIgnoreCase);
            if (!isExpandedDefinition) continue;
            string? id = ReadRasterProjectedAttribute(element, "id")?.Trim();
            if (!string.IsNullOrEmpty(id)) expandedDefinitionIds.Add(id!);
        }
        return expandedDefinitionIds.Count > 0
            && (root.Descendants().Any(element =>
                    element.Name.LocalName.Equals("style", StringComparison.Ordinal)
                    && ContainsLocalCssUrlReference(element.Value, expandedDefinitionIds))
                || root.DescendantsAndSelf().Any(element =>
                    ContainsLocalCssCustomPropertyUrlReference(ReadRasterInlineStyleAttribute(element), expandedDefinitionIds)));
    }

    // ChartForgeX projects non-XML attributes by local name into a dictionary, so a later
    // namespace-qualified attribute replaces an earlier value with the same local name.
    private static string? ReadRasterInlineStyleAttribute(XElement element) =>
        ReadRasterProjectedAttribute(element, "style");

    private static bool TryAddRenderedSvgExpansion(
        XElement element,
        SvgElementReferenceRegistry references,
        int maximumElements,
        ref int elementCount,
        ref int commandCount,
        OfficeTransform inheritedTransform,
        double viewX,
        double viewY,
        SvgRasterWorkBudget rasterWork,
        string? inheritedFill = null,
        string? inheritedStroke = null,
        string? inheritedMarkerStart = null,
        string? inheritedMarkerMid = null,
        string? inheritedMarkerEnd = null,
        SvgRasterStrokeStyle inheritedStrokeStyle = default,
        SvgRasterTextStyle inheritedTextStyle = default) {
        elementCount++;
        if (elementCount > maximumElements) return false;

        string name = element.Name.LocalName.ToLowerInvariant();
        if (name is "defs" or "title" or "desc" or "metadata" or "lineargradient" or "radialgradient" or "stop") return true;
        if (!TryResolveSupportedRasterTransform(
                element,
                inheritedTransform,
                viewX,
                viewY,
                out OfficeTransform transform)) return false;
        if (name == "use") {
            if (!TryReadRasterUsePlacement(element, out double useX, out double useY)) return false;
            transform = OfficeTransform.Translate(useX, useY).Then(transform);
            if (!IsSupportedSvgTransform(transform)) return false;
        }

        if (name == "svg"
            && !TryResolveNestedRasterViewportTransform(element, transform, out transform)) return false;

        if (!TryAddRenderedSvgPayloadComplexity(element, maximumElements, ref elementCount)) return false;
        string? fill = ResolveInheritedSvgPaint(element, "fill", inheritedFill);
        string? stroke = ResolveInheritedSvgPaint(element, "stroke", inheritedStroke);
        if (!TryResolveRasterStrokeStyle(element, inheritedStrokeStyle, out SvgRasterStrokeStyle strokeStyle)
            || !TryResolveRasterTextStyle(element, inheritedTextStyle, out SvgRasterTextStyle textStyle)
            || !rasterWork.TryChargeRenderedElement(element, transform, stroke, strokeStyle, textStyle)) return false;
        if (name == "textpath"
            && !TryAddRenderedSvgElementReference(
                element,
                "path",
                references,
                maximumElements,
                ref elementCount,
                ref commandCount,
                transform,
                viewX,
                viewY,
                rasterWork)) return false;

        string? marker = ResolveInheritedSvgPaint(element, "marker", inherited: null);
        string? markerStart = ResolveInheritedSvgPaint(element, "marker-start", marker ?? inheritedMarkerStart);
        string? markerMid = ResolveInheritedSvgPaint(element, "marker-mid", marker ?? inheritedMarkerMid);
        string? markerEnd = ResolveInheritedSvgPaint(element, "marker-end", marker ?? inheritedMarkerEnd);
        if (IsRenderedSvgPaintConsumer(name)) {
            if (!TryAddRenderedSvgPatternReference(
                    fill,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork)
                || !TryAddRenderedSvgPatternReference(
                    stroke,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork)) return false;
        }

        SvgMarkerPlacementCounts markerPlacements = CountSvgMarkerPlacements(element);
        if (markerPlacements.HasAny
            && (!TryAddRenderedSvgLocalReferenceApplications(
                    markerStart,
                    "marker",
                    markerPlacements.Start,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork)
                || !TryAddRenderedSvgLocalReferenceApplications(
                    markerMid,
                    "marker",
                    markerPlacements.Mid,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork)
                || !TryAddRenderedSvgLocalReferenceApplications(
                    markerEnd,
                    "marker",
                    markerPlacements.End,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork))) return false;

        foreach (string propertyName in RenderedSvgLocalReferenceProperties) {
            if (!TryAddRenderedSvgLocalReference(
                    ReadRasterPresentationProperty(element, propertyName),
                    propertyName,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork)) return false;
        }

        if (name == "use") {
            if (HasSeveralSvgReferences(element)) return false;
            SvgElementReferenceEntryResult useResult = references.TryEnterDetailed(
                element,
                out string referenceId,
                out XElement? target);
            if (useResult is SvgElementReferenceEntryResult.DepthExceeded or SvgElementReferenceEntryResult.Cycle) return false;
            if (useResult != SvgElementReferenceEntryResult.Entered) return !HasLocalSvgElementReference(element);
            try {
                if (!TryResolveRenderedUseTargetTransform(
                        element,
                        target!,
                        transform,
                        rasterWork,
                        out OfficeTransform targetTransform)) return false;
                return TryAddRenderedSvgExpansion(
                    target!,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    targetTransform,
                    viewX,
                    viewY,
                    rasterWork,
                    fill,
                    stroke,
                    markerStart,
                    markerMid,
                    markerEnd,
                    strokeStyle,
                    textStyle);
            } finally {
                references.Exit(referenceId);
            }
        }

        if (name is "pattern" or "filter") {
            SvgElementReferenceEntryResult inheritedDefinitionResult = references.TryEnterDetailed(
                element,
                name,
                out string inheritedDefinitionId,
                out XElement? inheritedDefinition);
            if (inheritedDefinitionResult is SvgElementReferenceEntryResult.DepthExceeded or SvgElementReferenceEntryResult.Cycle) return false;
            if (inheritedDefinitionResult != SvgElementReferenceEntryResult.Entered
                && HasLocalSvgElementReference(element)) return false;
            if (inheritedDefinitionResult == SvgElementReferenceEntryResult.Entered) {
                try {
                    if (!TryAddRenderedSvgDefinitionExpansion(
                            inheritedDefinition!,
                            references,
                            maximumElements,
                            ref elementCount,
                            ref commandCount,
                            transform,
                            viewX,
                            viewY,
                            rasterWork)) return false;
                } finally {
                    references.Exit(inheritedDefinitionId);
                }
            }
        }

        if (!TryAddSvgGeometryCommands(element, ref commandCount)) return false;
        foreach (XElement child in element.Elements()) {
            if (!TryAddRenderedSvgExpansion(
                    child,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork,
                    fill,
                    stroke,
                    markerStart,
                    markerMid,
                    markerEnd,
                    strokeStyle,
                    textStyle)) return false;
        }
        return true;
    }

    private static readonly string[] RenderedSvgLocalReferenceProperties = {
        "mask",
        "clip-path",
        "filter"
    };

    private static bool TryAddRenderedSvgLocalReference(
        string? value,
        string propertyName,
        SvgElementReferenceRegistry references,
        int maximumElements,
        ref int elementCount,
        ref int commandCount,
        OfficeTransform transform,
        double viewX,
        double viewY,
        SvgRasterWorkBudget rasterWork) {
        SvgElementReferenceEntryResult result = references.TryEnterLocalDetailed(
            value,
            out string referenceId,
            out XElement? target);
        if (result is SvgElementReferenceEntryResult.DepthExceeded or SvgElementReferenceEntryResult.Cycle) return false;
        if (result != SvgElementReferenceEntryResult.Entered) return !HasPotentialSvgUrlFunction(value);
        try {
            string targetName = target!.Name.LocalName;
            bool conservativeReferencePlacement =
                (propertyName.Equals("mask", StringComparison.OrdinalIgnoreCase)
                    && targetName.Equals("mask", StringComparison.OrdinalIgnoreCase))
                || (propertyName.Equals("clip-path", StringComparison.OrdinalIgnoreCase)
                    && targetName.Equals("clipPath", StringComparison.OrdinalIgnoreCase)
                    && string.Equals(
                        ReadRasterProjectedAttribute(target, "clipPathUnits")?.Trim(),
                        "objectBoundingBox",
                        StringComparison.OrdinalIgnoreCase));
            if (conservativeReferencePlacement) rasterWork.EnterConservativePlacement();
            try {
                return TryAddRenderedSvgDefinitionExpansion(
                    target!,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork);
            } finally {
                if (conservativeReferencePlacement) rasterWork.ExitConservativePlacement();
            }
        } finally {
            references.Exit(referenceId);
        }
    }

    private static bool TryAddRenderedSvgPatternReference(
        string? value,
        SvgElementReferenceRegistry references,
        int maximumElements,
        ref int elementCount,
        ref int commandCount,
        OfficeTransform transform,
        double viewX,
        double viewY,
        SvgRasterWorkBudget rasterWork) {
        SvgElementReferenceEntryResult result = references.TryEnterLocalDetailed(
            value,
            out string referenceId,
            out XElement? target);
        if (result is SvgElementReferenceEntryResult.DepthExceeded or SvgElementReferenceEntryResult.Cycle) return false;
        if (result != SvgElementReferenceEntryResult.Entered) return !HasPotentialSvgUrlFunction(value);
        try {
            string targetName = target!.Name.LocalName;
            if (targetName.Equals("linearGradient", StringComparison.OrdinalIgnoreCase)
                || targetName.Equals("radialGradient", StringComparison.OrdinalIgnoreCase)) {
                return TryValidateInheritedGradientReference(target, references);
            }
            if (!targetName.Equals("pattern", StringComparison.OrdinalIgnoreCase)) return false;
            // Pattern units, content units, viewBox, and preserveAspectRatio can remap every
            // descendant across the consumer bounds. Keep safe patterns compatible while
            // conservatively charging each expanded paint operation as a viewport repaint.
            rasterWork.EnterConservativePlacement();
            try {
                return TryAddRenderedSvgDefinitionExpansion(
                    target,
                    references,
                    maximumElements,
                    ref elementCount,
                    ref commandCount,
                    transform,
                    viewX,
                    viewY,
                    rasterWork);
            } finally {
                rasterWork.ExitConservativePlacement();
            }
        } finally {
            references.Exit(referenceId);
        }
    }

    private static bool TryValidateInheritedGradientReference(
        XElement gradient,
        SvgElementReferenceRegistry references) {
        SvgElementReferenceEntryResult result = references.TryEnterDetailed(
            gradient,
            gradient.Name.LocalName,
            out string referenceId,
            out XElement? inheritedGradient);
        if (result is SvgElementReferenceEntryResult.DepthExceeded or SvgElementReferenceEntryResult.Cycle) return false;
        if (result != SvgElementReferenceEntryResult.Entered) return !HasLocalSvgElementReference(gradient);
        try {
            return TryValidateInheritedGradientReference(inheritedGradient!, references);
        } finally {
            references.Exit(referenceId);
        }
    }

    private static bool HasPotentialSvgUrlFunction(string? value) =>
        ContainsPotentialCssIdentifier(value, "url");

    private static string? ResolveInheritedSvgPaint(XElement element, string propertyName, string? inherited) {
        string? value = ReadRasterPresentationProperty(element, propertyName);
        if (string.IsNullOrWhiteSpace(value)) return inherited;
        return value!.Trim().Equals("inherit", StringComparison.OrdinalIgnoreCase) ? inherited : value;
    }

    private static bool IsRenderedSvgPaintConsumer(string name) => name is not (
        "svg" or "g" or "a" or "switch" or "symbol" or "pattern" or "mask" or "clippath" or
        "filter" or "marker" or "style");

    private static bool TryAddSvgGeometryCommands(XElement element, ref int commandCount) {
        string name = element.Name.LocalName;
        int remaining = MaximumSvgPathCommands - commandCount;
        if (name.Equals("path", StringComparison.OrdinalIgnoreCase)) {
            _ = OfficeSvgPathDataParser.TryParse(
                ReadRasterProjectedAttribute(element, "d"),
                remaining + 1,
                out IReadOnlyList<OfficePathCommand> commands,
                out bool commandLimitExceeded);
            if (commandLimitExceeded || commands.Count > remaining) return false;
            commandCount += commands.Count;
            return true;
        }

        bool close = name.Equals("polygon", StringComparison.OrdinalIgnoreCase);
        if (!close && !name.Equals("polyline", StringComparison.OrdinalIgnoreCase)) return true;
        int maximumValues = (remaining + 1) * 2;
        bool parsed = TryParseNumberList(
            ReadRasterProjectedAttribute(element, "points"),
            maximumValues,
            out IReadOnlyList<double> values,
            out bool valueLimitExceeded);
        if (valueLimitExceeded) return false;
        int elementCommands = values.Count / 2;
        if (parsed && close && values.Count >= 6 && values.Count % 2 == 0) elementCommands++;
        if (elementCommands > remaining) return false;
        commandCount += elementCommands;
        return true;
    }

    private static bool TryReadSvgTransform(XElement element, ref int unsupported, out OfficeTransform parsed) {
        parsed = OfficeTransform.Identity;
        string? value = ReadPresentationProperty(element, "transform");
        if (string.IsNullOrWhiteSpace(value) || IsSvgIdentityTransformValue(value!)) return false;
        if (value!.Any(character => char.IsWhiteSpace(character) && !IsSvgCssWhitespace(character))) {
            unsupported++;
            return false;
        }
        bool css = ReadPresentationProperty(element, "transform", styleOnly: true) != null;
        if (OfficeSvgTransformParser.TryParse(value, css, out parsed, out bool ignored)) return true;
        // Browsers ignore a transform with a wrong unit or without its commas.
        if (!ignored) unsupported++;
        return false;
    }

    /// <summary>
    /// The transform of the outermost element. It moves the finished picture, so its lengths are pixels of the viewport
    /// rather than view box units, and it turns around the middle unless the style names another origin.
    /// </summary>
    private static OfficeTransform ResolveRootTransform(XElement root, OfficeTransform inherited, double viewWidth, double viewHeight,
        double viewportWidth, double viewportHeight, ref int unsupported) {
        if (!TryReadSvgTransform(root, ref unsupported, out OfficeTransform parsed)) return inherited;
        if (!TryReadSvgTransformOrigin(root, 0D, 0D, viewportWidth, viewportHeight, out double x, out double y)) {
            (x, y) = (viewportWidth / 2D, viewportHeight / 2D);
        }
        parsed = OfficeTransform.Translate(-x, -y).Then(parsed).Then(OfficeTransform.Translate(x, y));
        // The limits apply to pixels of the viewport, because units of the view box can be far smaller.
        OfficeTransform fit = ResolveRootFit(root, viewWidth, viewHeight, viewportWidth, viewportHeight);
        // The fit only scales and moves, and its scale can be too small for the general inverse.
        double unscaleX = 1D / fit.M11, unscaleY = 1D / fit.M22;
        if (IsSupportedSvgTransform(parsed) && !double.IsInfinity(unscaleX) && !double.IsInfinity(unscaleY)) {
            return inherited.Then(fit).Then(parsed).Then(OfficeTransform.Translate(-fit.OffsetX, -fit.OffsetY)).Then(OfficeTransform.Scale(unscaleX, unscaleY));
        }
        unsupported++;
        return inherited;
    }

    /// <summary>Fits the view box of the outermost element into its viewport, with the space beside it that its alignment leaves.</summary>
    private static OfficeTransform ResolveRootFit(XElement root, double viewWidth, double viewHeight, double viewportWidth, double viewportHeight) {
        if (viewWidth == viewportWidth && viewHeight == viewportHeight) return OfficeTransform.Identity;
        if (!TryParsePreserveAspectRatio(root.Attribute("preserveAspectRatio")?.Value, out SvgAspectAlignment alignment, out bool slice)) {
            (alignment, slice) = (SvgAspectAlignment.XMidYMid, false);
        }
        return ResolveViewportTransform(viewWidth, viewHeight, viewportWidth, viewportHeight, alignment, slice);
    }

    private static OfficeTransform ResolveTransform(
        XElement element,
        OfficeTransform inherited,
        double viewX,
        double viewY,
        ref int unsupported) {
        if (!TryReadSvgTransform(element, ref unsupported, out OfficeTransform parsed)) return inherited;
        if (TryResolveSvgTransformOrigin(element, out double originX, out double originY)) {
            parsed = OfficeTransform.Translate(-originX, -originY).Then(parsed).Then(OfficeTransform.Translate(originX, originY));
        }
        OfficeTransform normalized = OfficeTransform.Translate(viewX, viewY)
            .Then(parsed)
            .Then(OfficeTransform.Translate(-viewX, -viewY));
        OfficeTransform combined = normalized.Then(inherited);
        if (!IsSupportedSvgTransform(combined)) {
            unsupported++;
            return inherited;
        }
        return combined;
    }

    /// <summary>Reads transform-origin. Percentages and keywords refer to the nearest viewport, the default box of SVG content.</summary>
    private static bool TryResolveSvgTransformOrigin(XElement element, out double x, out double y) {
        double width = 0D, height = 0D, left = 0D, top = 0D;
        foreach (XElement ancestor in element.Ancestors()) {
            if (ancestor.Name.LocalName != "svg") continue;
            if (TryParseNumberList(ancestor.Attribute("viewBox")?.Value, out IReadOnlyList<double> viewBox) && viewBox.Count == 4) {
                (left, top, width, height) = (viewBox[0], viewBox[1], viewBox[2], viewBox[3]);
                break;
            }
            if (TrySvgLength(ancestor.Attribute("width")?.Value, out width) && TrySvgLength(ancestor.Attribute("height")?.Value, out height)) break;
        }
        return TryReadSvgTransformOrigin(element, left, top, width, height, out x, out y);
    }

    private static bool TryReadSvgTransformOrigin(XElement element, double left, double top, double width, double height, out double x, out double y) {
        x = y = 0D;
        string? value = ReadPresentationProperty(element, "transform-origin");
        if (string.IsNullOrWhiteSpace(value)) return false;
        string[] parts = value!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        if (parts.Length is 0 or > 3) return false;
        string horizontal = parts[0].ToLowerInvariant(), vertical = parts.Length > 1 ? parts[1].ToLowerInvariant() : "center";
        if (horizontal is "top" or "bottom" || vertical is "left" or "right") (horizontal, vertical) = (vertical, horizontal);
        return TryOrigin(horizontal, left, width, out x) && TryOrigin(vertical, top, height, out y);

        static bool TryOrigin(string text, double start, double extent, out double result) {
            result = start;
            if (text is "left" or "top") return true;
            if (text == "center") result += extent / 2D;
            else if (text is "right" or "bottom") result += extent;
            else {
                if (!TryViewportLength(text, extent, out result, out bool percentage)) return false;
                if (percentage) result += start;
            }
            return true;
        }
    }

    private static bool IsSvgIdentityTransformValue(string value) =>
        TrimSvgCssWhitespace(value).Equals("none", StringComparison.OrdinalIgnoreCase);

    private static bool IsSupportedSvgTransform(OfficeTransform transform) =>
        Math.Abs(transform.M11) <= MaximumSvgTransformCoefficient &&
        Math.Abs(transform.M12) <= MaximumSvgTransformCoefficient &&
        Math.Abs(transform.M21) <= MaximumSvgTransformCoefficient &&
        Math.Abs(transform.M22) <= MaximumSvgTransformCoefficient &&
        Math.Abs(transform.OffsetX) <= MaximumSvgTransformOffset &&
        Math.Abs(transform.OffsetY) <= MaximumSvgTransformOffset;

    private static void ApplyTransform(OfficeDrawingShape drawingShape, OfficeTransform transform) {
        if (transform == OfficeTransform.Identity) return;
        OfficeTransform local = OfficeTransform.Translate(drawingShape.X, drawingShape.Y)
            .Then(transform)
            .Then(OfficeTransform.Translate(-drawingShape.X, -drawingShape.Y));
        OfficeShape shape = drawingShape.Shape;
        shape.Transform = shape.Transform.HasValue ? shape.Transform.Value.Then(local) : local;
    }

    private static OfficeDrawingShape? CreateRectangle(
        XElement element,
        in SvgPaintContext style,
        double viewX,
        double viewY,
        double viewportWidth,
        double viewportHeight,
        ref int unsupported) {
        if (!TryViewportLength(element, "width", viewportWidth, out double width)
            || !TryViewportLength(element, "height", viewportHeight, out double height)
            || width <= 0D
            || height <= 0D) return null;
        double x = ReadViewportCoordinate(element, "x", viewX, viewportWidth);
        double y = ReadViewportCoordinate(element, "y", viewY, viewportHeight);
        bool hasRx = TryViewportLength(element, "rx", viewportWidth, out double rx) && rx >= 0D;
        bool hasRy = TryViewportLength(element, "ry", viewportHeight, out double ry) && ry >= 0D;
        // A radius that is not given follows the other one; a given zero keeps the corners square.
        if (!hasRx) rx = hasRy ? ry : 0D;
        if (!hasRy) ry = rx;
        rx = Math.Min(rx, width / 2D);
        ry = Math.Min(ry, height / 2D);
        OfficeShape shape;
        if (rx > 0D && ry > 0D) {
            shape = Math.Abs(rx - ry) <= 0.0001D
                ? OfficeShape.RoundedRectangle(width, height, rx)
                : CreateEllipticalCornerRectangle(width, height, rx, ry);
        } else {
            shape = OfficeShape.Rectangle(width, height);
        }
        ApplyPaint(shape, style);
        return new OfficeDrawingShape(shape, x, y);
    }

    private static OfficeShape CreateEllipticalCornerRectangle(double width, double height, double rx, double ry) {
        const double Kappa = 0.5522847498307936D;
        double kx = rx * (1D - Kappa), ky = ry * (1D - Kappa);
        static OfficePoint P(double x, double y) => new OfficePoint(x, y);
        return OfficeShape.Path(new List<OfficePathCommand> {
            OfficePathCommand.MoveTo(P(rx, 0D)),
            OfficePathCommand.LineTo(P(width - rx, 0D)),
            OfficePathCommand.CubicBezierTo(P(width - kx, 0D), P(width, ky), P(width, ry)),
            OfficePathCommand.LineTo(P(width, height - ry)),
            OfficePathCommand.CubicBezierTo(P(width, height - ky), P(width - kx, height), P(width - rx, height)),
            OfficePathCommand.LineTo(P(rx, height)),
            OfficePathCommand.CubicBezierTo(P(kx, height), P(0D, height - ky), P(0D, height - ry)),
            OfficePathCommand.LineTo(P(0D, ry)),
            OfficePathCommand.CubicBezierTo(P(0D, ky), P(kx, 0D), P(rx, 0D)),
            OfficePathCommand.Close()
        });
    }

    private static OfficeDrawingShape? CreateCircle(
        XElement element,
        in SvgPaintContext style,
        double viewX,
        double viewY,
        double viewportWidth,
        double viewportHeight) {
        double normalizedDiagonal = Math.Sqrt((viewportWidth * viewportWidth) + (viewportHeight * viewportHeight)) / Math.Sqrt(2D);
        if (!TryViewportLength(element, "r", normalizedDiagonal, out double radius) || radius <= 0D) return null;
        double x = ReadViewportCoordinate(element, "cx", viewX, viewportWidth) - radius;
        double y = ReadViewportCoordinate(element, "cy", viewY, viewportHeight) - radius;
        OfficeShape shape = OfficeShape.Ellipse(radius * 2D, radius * 2D);
        ApplyPaint(shape, style);
        return new OfficeDrawingShape(shape, x, y);
    }

    private static OfficeDrawingShape? CreateEllipse(
        XElement element,
        in SvgPaintContext style,
        double viewX,
        double viewY,
        double viewportWidth,
        double viewportHeight) {
        // A radius that is missing or not valid follows the other one.
        bool hasX = TryViewportLength(element, "rx", viewportWidth, out double radiusX) && radiusX >= 0D;
        bool hasY = TryViewportLength(element, "ry", viewportHeight, out double radiusY) && radiusY >= 0D;
        if (!hasX) radiusX = hasY ? radiusY : 0D;
        if (!hasY) radiusY = radiusX;
        if (radiusX <= 0D
            || radiusY <= 0D) return null;
        double x = ReadViewportCoordinate(element, "cx", viewX, viewportWidth) - radiusX;
        double y = ReadViewportCoordinate(element, "cy", viewY, viewportHeight) - radiusY;
        OfficeShape shape = OfficeShape.Ellipse(radiusX * 2D, radiusY * 2D);
        ApplyPaint(shape, style);
        return new OfficeDrawingShape(shape, x, y);
    }

    private static OfficeDrawingShape? CreateLine(
        XElement element,
        in SvgPaintContext style,
        double viewX,
        double viewY,
        double viewportWidth,
        double viewportHeight) {
        double x1 = ReadViewportCoordinate(element, "x1", viewX, viewportWidth);
        double y1 = ReadViewportCoordinate(element, "y1", viewY, viewportHeight);
        double x2 = ReadViewportCoordinate(element, "x2", viewX, viewportWidth);
        double y2 = ReadViewportCoordinate(element, "y2", viewY, viewportHeight);
        if (x1 == x2 && y1 == y2) return null;
        OfficeShape shape = OfficeShape.Line(x1, y1, x2, y2);
        shape.FillColor = null;
        shape.StrokeColor = style.Stroke;
        shape.StrokeGradient = style.StrokeGradient;
        shape.StrokeRadialGradient = style.StrokeRadialGradient;
        shape.StrokeWidth = style.StrokeWidth;
        shape.StrokeOpacity = style.StrokeOpacity * style.Opacity;
        shape.StrokeDashStyle = style.DashStyle;
        shape.SetStrokeDashArray(style.DashArray, style.DashOffset);
        shape.StrokeLineCap = style.LineCap;
        shape.StrokeLineJoin = style.LineJoin;
        shape.StrokeMiterLimit = style.MiterLimit;
        double x = Math.Min(x1, x2);
        double y = Math.Min(y1, y2);
        return new OfficeDrawingShape(shape, x, y);
    }

    private static OfficeDrawingShape? CreatePolygon(XElement element, in SvgPaintContext style, double viewX,
        double viewY, bool close, ref int pathCommands, ref bool pathCommandLimitExceeded, int maximumGeometryCommands = MaximumSvgPathCommands) {
        int remainingCommands = maximumGeometryCommands - pathCommands;
        if (remainingCommands <= 0) {
            int minimumValues = close ? 6 : 4;
            _ = TryParseNumberList(element.Attribute("points")?.Value, minimumValues,
                out IReadOnlyList<double> probeValues, out _);
            pathCommandLimitExceeded |= probeValues.Count >= minimumValues;
            return null;
        }
        bool parsed = TryParseNumberList(element.Attribute("points")?.Value, remainingCommands * 2,
            out IReadOnlyList<double> values, out bool limitExceeded);
        // Browsers draw no shape with malformed points, but they leave out an odd last coordinate.
        if (!parsed || values.Count < 4) {
            if (limitExceeded) {
                pathCommands = maximumGeometryCommands;
                pathCommandLimitExceeded = true;
            } else if (values.Count > 0) {
                int parsedCommands = Math.Max(1, (values.Count + 1) / 2);
                pathCommands += Math.Min(remainingCommands, parsedCommands);
            }
            return null;
        }
        int commandCount = values.Count / 2;
        if (close) commandCount++;
        if (commandCount > remainingCommands) {
            pathCommands = maximumGeometryCommands;
            pathCommandLimitExceeded = true;
            return null;
        }
        var points = new List<OfficePoint>(values.Count / 2);
        for (int index = 0; index + 1 < values.Count; index += 2) points.Add(new OfficePoint(values[index] - viewX, values[index + 1] - viewY));
        double minX = points.Min(point => point.X);
        double minY = points.Min(point => point.Y);
        OfficeShape shape;
        if (close && points.Count > 2) {
            shape = OfficeShape.Polygon(points);
        } else {
            var commands = new List<OfficePathCommand> { OfficePathCommand.MoveTo(points[0]) };
            for (int index = 1; index < points.Count; index++) commands.Add(OfficePathCommand.LineTo(points[index]));
            try {
                shape = OfficeShape.Path(commands);
            } catch (ArgumentException) {
                return null;
            }
            shape.FillColor = null;
        }
        pathCommands += commandCount;
        ApplyPaint(shape, style);
        return new OfficeDrawingShape(shape, minX, minY);
    }

    private static OfficeDrawingShape? CreatePath(XElement element, in SvgPaintContext style, double viewX,
        double viewY, ref int pathCommands, ref bool pathCommandLimitExceeded, int maximumGeometryCommands = MaximumSvgPathCommands) {
        int remaining = maximumGeometryCommands - pathCommands;
        if (remaining <= 0) {
            _ = OfficeSvgPathDataParser.TryParse(element.Attribute("d")?.Value, 1,
                out IReadOnlyList<OfficePathCommand> probeCommands, out _);
            pathCommandLimitExceeded |= probeCommands.Count > 0;
            return null;
        }
        if (!OfficeSvgPathDataParser.TryParse(element.Attribute("d")?.Value, remaining,
                out IReadOnlyList<OfficePathCommand> parsed, out bool commandLimitExceeded)) {
            if (commandLimitExceeded) {
                pathCommands = maximumGeometryCommands;
                pathCommandLimitExceeded = true;
                return null;
            }
            // Malformed data draws up to the error.
            if (!parsed.Any(command => command.Kind is not (OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close))) {
                pathCommands += Math.Min(remaining, parsed.Count);
                return null;
            }
        }
        pathCommands += parsed.Count;
        var commands = new List<OfficePathCommand>(parsed.Count + 1);
        double minX = double.PositiveInfinity;
        double minY = double.PositiveInfinity;
        double maxX = double.NegativeInfinity;
        double maxY = double.NegativeInfinity;
        foreach (OfficePathCommand source in parsed) {
            OfficePathCommand command = source.Translate(viewX, viewY);
            commands.Add(command);
            IncludeCommandBounds(command, ref minX, ref minY, ref maxX, ref maxY);
        }
        if (double.IsInfinity(minX) || double.IsInfinity(minY)) return null;
        // A flat path gets an extent, because a drawing keeps no shape without one.
        if (IsFlatSvgExtent(minX, maxX)) commands.Add(OfficePathCommand.MoveTo(maxX + 0.0001D, maxY));
        if (IsFlatSvgExtent(minY, maxY)) commands.Add(OfficePathCommand.MoveTo(maxX, maxY + 0.0001D));
        OfficeShape shape;
        try {
            shape = OfficeShape.Path(commands);
        } catch (ArgumentException) {
            return null;
        }
        ApplyPaint(shape, style);
        return new OfficeDrawingShape(shape, minX, minY);
    }

    internal static void IncludeCommandBounds(
        OfficePathCommand command,
        ref double minX,
        ref double minY,
        ref double maxX,
        ref double maxY) {
        switch (command.Kind) {
            case OfficePathCommandKind.MoveTo:
            case OfficePathCommandKind.LineTo:
                IncludePoint(command.Point, ref minX, ref minY, ref maxX, ref maxY);
                break;
            case OfficePathCommandKind.QuadraticBezierTo:
                IncludePoint(command.ControlPoint1, ref minX, ref minY, ref maxX, ref maxY);
                IncludePoint(command.Point, ref minX, ref minY, ref maxX, ref maxY);
                break;
            case OfficePathCommandKind.CubicBezierTo:
                IncludePoint(command.ControlPoint1, ref minX, ref minY, ref maxX, ref maxY);
                IncludePoint(command.ControlPoint2, ref minX, ref minY, ref maxX, ref maxY);
                IncludePoint(command.Point, ref minX, ref minY, ref maxX, ref maxY);
                break;
        }
    }

    private static void IncludePoint(
        OfficePoint point,
        ref double minX,
        ref double minY,
        ref double maxX,
        ref double maxY) {
        minX = Math.Min(minX, point.X);
        minY = Math.Min(minY, point.Y);
        maxX = Math.Max(maxX, point.X);
        maxY = Math.Max(maxY, point.Y);
    }

    private static SvgPaintContext ResolvePaintContext(XElement element, in SvgPaintContext inherited, SvgPaintServerRegistry paintServers, ref int unsupported) {
        SvgPaintContext result = ResolveAuthoredPaintContext(element, inherited, paintServers, ref unsupported);
        if (!result.ClipContent) return result;
        result.SetFill(new SvgResolvedPaint(OfficeColor.White));
        result.SetStroke(default);
        result.Opacity = result.FillOpacity = 1D;
        result.TextDecoration = SvgTextDecorationLine.None;
        result.MarkerStart = result.MarkerMid = result.MarkerEnd = null;
        result.FillRule = ResolveSvgClipRule(element, inherited.FillRule);
        return result;
    }

    private static bool IsSvgFontPropertyName(string name) => name.TrimStart().StartsWith("font", StringComparison.OrdinalIgnoreCase);

    private static SvgPaintContext ResolveAuthoredPaintContext(XElement element, in SvgPaintContext inherited, SvgPaintServerRegistry paintServers, ref int unsupported) {
        SvgPaintContext result = inherited;
        // unicode-bidi is not inherited. Keep it separate from the inherited direction property so
        // plaintext can choose its base direction after all attributes and declarations are applied.
        result.InheritedPlaintextBidi = inherited.PlaintextBidi;
        // A text container's plaintext bidi scope still governs descendants even though the
        // unicode-bidi CSS property itself is non-inherited.
        result.AncestorPlaintextBidi = inherited.AncestorPlaintextBidi || inherited.PlaintextBidi;
        result.PlaintextBidi = false;
        result.InheritedAlignmentBaseline = inherited.AlignmentBaseline;
        result.AlignmentBaseline = null;
        result.InheritedFontSize = inherited.FontSize;
        result.InheritedTextDecoration = inherited.TextDecoration;
        ApplyProperty("color", element.Attribute("color")?.Value, paintServers, ref result, ref unsupported);
        string? styleText = element.Attribute("style")?.Value;
        string[] declarations = string.IsNullOrWhiteSpace(styleText) ? Array.Empty<string>() : styleText!.Split(';');
        foreach (string declaration in declarations) {
            int colon = declaration.IndexOf(':');
            if (colon <= 0 || !declaration.Substring(0, colon).Trim().Equals("color", StringComparison.OrdinalIgnoreCase)) continue;
            ApplyProperty("color", declaration.Substring(colon + 1).Trim(), paintServers, ref result, ref unsupported);
        }
        ApplyProperty("fill", element.Attribute("fill")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke", element.Attribute("stroke")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("opacity", element.Attribute("opacity")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("fill-opacity", element.Attribute("fill-opacity")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke-opacity", element.Attribute("stroke-opacity")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-size", element.Attribute("font-size")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("paint-order", element.Attribute("paint-order")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke-linecap", element.Attribute("stroke-linecap")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke-linejoin", element.Attribute("stroke-linejoin")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke-miterlimit", element.Attribute("stroke-miterlimit")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("fill-rule", element.Attribute("fill-rule")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("image-rendering", element.Attribute("image-rendering")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("shape-rendering", element.Attribute("shape-rendering")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-family", element.Attribute("font-family")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("letter-spacing", element.Attribute("letter-spacing")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("word-spacing", element.Attribute("word-spacing")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("text-decoration", element.Attribute("text-decoration")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-style", element.Attribute("font-style")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-stretch", element.Attribute("font-stretch")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-weight", element.Attribute("font-weight")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-variation-settings", element.Attribute("font-variation-settings")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-feature-settings", element.Attribute("font-feature-settings")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-language-override", element.Attribute("font-language-override")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("font-palette", element.Attribute("font-palette")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("writing-mode", element.Attribute("writing-mode")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("text-orientation", element.Attribute("text-orientation")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("text-anchor", element.Attribute("text-anchor")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("unicode-bidi", element.Attribute("unicode-bidi")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("direction", element.Attribute("direction")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("alignment-baseline", element.Attribute("alignment-baseline")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("dominant-baseline", element.Attribute("dominant-baseline")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("baseline-shift", element.Attribute("baseline-shift")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("display", element.Attribute("display")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("visibility", element.Attribute("visibility")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("filter", element.Attribute("filter")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("clip-path", element.Attribute("clip-path")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("marker-start", element.Attribute("marker-start")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("marker-mid", element.Attribute("marker-mid")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("marker-end", element.Attribute("marker-end")?.Value, paintServers, ref result, ref unsupported);
        string? authoredLineHeight = element.Attribute("line-height")?.Value;
        // Lengths in em follow the font size of the element, wherever its style sets it.
        foreach (string declaration in declarations) {
            int colon = declaration.IndexOf(':');
            if (colon <= 0 || !IsSvgFontPropertyName(declaration.Substring(0, colon))) continue;
            ApplyProperty(declaration.Substring(0, colon).Trim(), declaration.Substring(colon + 1).Trim(), paintServers, ref result, ref unsupported);
        }
        ApplyProperty("stroke-width", element.Attribute("stroke-width")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke-dasharray", element.Attribute("stroke-dasharray")?.Value, paintServers, ref result, ref unsupported);
        ApplyProperty("stroke-dashoffset", element.Attribute("stroke-dashoffset")?.Value, paintServers, ref result, ref unsupported);
        foreach (string declaration in declarations) {
            int colon = declaration.IndexOf(':');
            if (colon <= 0 || IsSvgFontPropertyName(declaration.Substring(0, colon))) continue;
            string name = declaration.Substring(0, colon).Trim();
            if (name.Equals("color", StringComparison.OrdinalIgnoreCase)
                || name.Equals("line-height", StringComparison.OrdinalIgnoreCase)
                || name.Equals("baseline-shift", StringComparison.OrdinalIgnoreCase)) continue;
            ApplyProperty(name, declaration.Substring(colon + 1).Trim(), paintServers, ref result, ref unsupported);
        }
        if (TryResolveInlineProperty(declarations, "baseline-shift", IsValidBaselineShiftValue, out string? inlineBaselineShift, out int invalidBaselineShifts)) {
            ApplyProperty("baseline-shift", inlineBaselineShift, paintServers, ref result, ref unsupported);
        }
        unsupported += invalidBaselineShifts;
        if (TryResolveInlineProperty(
                declarations,
                "line-height",
                candidate => candidate.Equals("inherit", StringComparison.OrdinalIgnoreCase) || TryParseLineHeight(candidate, result.FontSize, out _),
                out string? inlineLineHeight,
                out int invalidLineHeights)) {
            authoredLineHeight = inlineLineHeight;
        }
        unsupported += invalidLineHeights;
        ApplyProperty("line-height", authoredLineHeight, paintServers, ref result, ref unsupported);
        result.LetterSpacing = result.LetterSpacing.Resolve(result.FontSize);
        result.WordSpacing = result.WordSpacing.Resolve(result.FontSize);
        return result;
    }

    private static bool TryResolveInlineProperty(
        IEnumerable<string> declarations,
        string propertyName,
        Func<string, bool> validator,
        out string? value,
        out int invalidCount) {
        value = null;
        invalidCount = 0;
        bool hasWinner = false;
        bool winnerIsImportant = false;
        foreach (string declaration in declarations) {
            int colon = declaration.IndexOf(':');
            if (colon <= 0 || !declaration.Substring(0, colon).Trim().Equals(propertyName, StringComparison.OrdinalIgnoreCase)) continue;
            string candidate = declaration.Substring(colon + 1).Trim();
            bool important = TryStripImportant(candidate, out candidate);
            if (!validator(candidate)) {
                invalidCount++;
                continue;
            }
            if (hasWinner && winnerIsImportant && !important) continue;
            value = candidate;
            hasWinner = true;
            winnerIsImportant = important;
        }
        return hasWinner;
    }

    private static bool TryStripImportant(string value, out string normalized) {
        normalized = value.Trim();
        int bang = normalized.LastIndexOf('!');
        if (bang < 0 || !normalized.Substring(bang + 1).Trim().Equals("important", StringComparison.OrdinalIgnoreCase)) return false;
        normalized = normalized.Substring(0, bang).Trim();
        return true;
    }

    private static void ApplyProperty(string name, string? value, SvgPaintServerRegistry paintServers, ref SvgPaintContext style, ref int unsupported) {
        if (string.IsNullOrWhiteSpace(value)) return;
        string normalized = ResolveSvgLightDark(value!).Trim();
        switch (name.Trim().ToLowerInvariant()) {
            case "image-rendering":
                switch (normalized.ToLowerInvariant()) {
                    case "optimizespeed": case "pixelated": case "crisp-edges":
                        style.NearestNeighborImages = true;
                        break;
                    case "auto": case "optimizequality": case "smooth": case "high-quality":
                        style.NearestNeighborImages = false;
                        break;
                    default: unsupported++; break;
                }
                return;
            case "shape-rendering":
                switch (normalized.ToLowerInvariant()) {
                    case "crispedges":
                        style.CrispEdges = true;
                        break;
                    case "auto":
                    case "optimizespeed":
                    case "geometricprecision":
                    case "initial":
                        style.CrispEdges = false;
                        break;
                    case "inherit":
                    case "unset":
                        break;
                    default:
                        unsupported++;
                        break;
                }
                break;
            case "color":
                if (normalized.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) break;
                if (!OfficeColor.TryParse(normalized, OfficeColorSyntax.Css, out OfficeColor currentColor)) unsupported++;
                else {
                    // Inherited paint keeps the keyword, not the color it had there.
                    style.Color = currentColor;
                    if (style.FillFollowsColor) style.SetFill(new SvgResolvedPaint(currentColor));
                    if (style.StrokeFollowsColor) style.SetStroke(new SvgResolvedPaint(currentColor));
                }
                break;
            case "fill":
                if (normalized.StartsWith("context-", StringComparison.OrdinalIgnoreCase)) {
                    style.SetFill(style.ResolveContextPaint(normalized));
                    style.FillFollowsColor = false;
                    style.FillFallback = null;
                    break;
                }
                if (!TryPaint(normalized, paintServers, style.Color, out SvgResolvedPaint fill)) {
                    if (!paintServers.IsMissing(normalized)) unsupported++;
                    if (normalized.StartsWith("url(", StringComparison.OrdinalIgnoreCase)) style.SetFill(default);
                }
                else style.SetFill(fill);
                style.FillFollowsColor = normalized.Equals("currentcolor", StringComparison.OrdinalIgnoreCase);
                style.FillFallback = ReadPaintFallback(normalized, style.Color);
                break;
            case "stroke":
                if (normalized.StartsWith("context-", StringComparison.OrdinalIgnoreCase)) {
                    style.SetStroke(style.ResolveContextPaint(normalized));
                    style.StrokeFollowsColor = false;
                    style.StrokeFallback = null;
                    break;
                }
                if (!TryPaint(normalized, paintServers, style.Color, out SvgResolvedPaint stroke)) {
                    if (!paintServers.IsMissing(normalized)) unsupported++;
                    if (normalized.StartsWith("url(", StringComparison.OrdinalIgnoreCase)) style.SetStroke(default);
                }
                else style.SetStroke(stroke);
                style.StrokeFollowsColor = normalized.Equals("currentcolor", StringComparison.OrdinalIgnoreCase);
                style.StrokeFallback = ReadPaintFallback(normalized, style.Color);
                break;
            case "stroke-width":
                if (!TrySvgStrokeLength(normalized, style.DashPercentageReference, out double strokeWidth, style.FontSize) || strokeWidth < 0D) unsupported++;
                else style.StrokeWidth = strokeWidth;
                break;
            case "opacity":
                if (!TryUnit(normalized, out double opacity)) unsupported++;
                else style.Opacity *= opacity;
                break;
            case "fill-opacity":
                if (!TryUnit(normalized, out double fillOpacity)) unsupported++;
                else style.FillOpacity = fillOpacity;
                break;
            case "stroke-opacity":
                if (!TryUnit(normalized, out double strokeOpacity)) unsupported++;
                else style.StrokeOpacity = strokeOpacity;
                break;
            case "stroke-dasharray":
                if (normalized.Equals("none", StringComparison.OrdinalIgnoreCase)) {
                    style.DashStyle = OfficeStrokeDashStyle.Solid;
                    style.DashArray = Array.Empty<double>();
                    style.DashOffset = 0D;
                }
                else if (TryParseSvgDashArray(normalized, style.DashPercentageReference, out IReadOnlyList<double> dash, style.FontSize)) {
                    style.DashStyle = OfficeStrokeDashStyle.Dash;
                    style.DashArray = dash;
                }
                else if (IsZeroSvgDashArray(normalized, style.DashPercentageReference, style.FontSize)) {
                    // Dashes that are all zero draw a solid line.
                    style.DashStyle = OfficeStrokeDashStyle.Solid;
                    style.DashArray = Array.Empty<double>();
                }
                else unsupported++;
                break;
            case "stroke-dashoffset":
                if (!TrySvgStrokeLength(normalized, style.DashPercentageReference, out double dashOffset, style.FontSize)) unsupported++;
                else style.DashOffset = dashOffset;
                break;
            case "marker":
                foreach (string side in new[] { "marker-start", "marker-mid", "marker-end" }) ApplyProperty(side, normalized, paintServers, ref style, ref unsupported);
                break;
            case "paint-order":
                if (TryParsePaintOrder(normalized, out string? paintOrder)) style.PaintOrder = paintOrder;
                break;
            case "stroke-linecap":
                if (normalized.Equals("butt", StringComparison.OrdinalIgnoreCase)) style.LineCap = OfficeStrokeLineCap.Butt;
                else if (normalized.Equals("round", StringComparison.OrdinalIgnoreCase)) style.LineCap = OfficeStrokeLineCap.Round;
                else if (normalized.Equals("square", StringComparison.OrdinalIgnoreCase)) style.LineCap = OfficeStrokeLineCap.Square;
                break;
            case "stroke-linejoin":
                if (normalized.Equals("miter", StringComparison.OrdinalIgnoreCase)) style.LineJoin = OfficeStrokeLineJoin.Miter;
                else if (normalized.Equals("round", StringComparison.OrdinalIgnoreCase)) style.LineJoin = OfficeStrokeLineJoin.Round;
                else if (normalized.Equals("bevel", StringComparison.OrdinalIgnoreCase)) style.LineJoin = OfficeStrokeLineJoin.Bevel;
                break;
            case "stroke-miterlimit":
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out double miterLimit)
                    || double.IsNaN(miterLimit) || double.IsInfinity(miterLimit)) unsupported++;
                else if (miterLimit >= 1D) style.MiterLimit = miterLimit;
                break;
            case "fill-rule":
                if (normalized.Equals("nonzero", StringComparison.OrdinalIgnoreCase)) style.FillRule = OfficeFillRule.NonZero;
                else if (normalized.Equals("evenodd", StringComparison.OrdinalIgnoreCase)) style.FillRule = OfficeFillRule.EvenOdd;
                else unsupported++;
                break;
            case "font-family":
                if (OfficeFontFamilyParser.Parse(normalized).Count == 0) unsupported++;
                else {
                    style.AuthoredFontFamily = normalized;
                    style.FontFamily = ResolveSvgGenericFontFamilies(normalized);
                }
                break;
            case "font-size":
                if (!TryRelativeSvgFontSize(normalized, style.InheritedFontSize, style.RootFontSize, out double fontSize) && !TrySvgFontSize(normalized, out fontSize)) unsupported++;
                else style.FontSize = fontSize;
                break;
            case "letter-spacing":
                if (!SvgTextSpacing.TryParse(normalized, ref style.LetterSpacing)) unsupported++;
                break;
            case "word-spacing":
                if (!SvgTextSpacing.TryParse(normalized, ref style.WordSpacing)) unsupported++;
                break;
            case "text-decoration":
            case "text-decoration-line":
                if (!TryApplySvgTextDecoration(normalized, ref style)) unsupported++;
                break;
            case "line-height":
                if (normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase)) break;
                if (!TryParseLineHeight(normalized, style.FontSize, out SvgLineHeight lineHeight)) unsupported++;
                else style.LineHeight = lineHeight;
                break;
            case "font-style":
                if (!OfficeFontFaceCssParser.TrySlant(normalized, style.FontFace, out OfficeFontSlant slant, out double angle)) { unsupported++; break; }
                style.FontFace = new OfficeFontFaceDescriptor(style.FontFace.Weight, style.FontFace.StretchPercent, slant, angle);
                style.FontStyle = (style.FontStyle & ~(OfficeFontStyle.Bold | OfficeFontStyle.Italic)) | style.FontFace.ToStyle();
                break;
            case "font-weight":
                if (!OfficeFontFaceCssParser.TryWeight(normalized, style.FontFace.Weight, out int weight)) { unsupported++; break; }
                style.FontFace = new OfficeFontFaceDescriptor(weight, style.FontFace.StretchPercent, style.FontFace.Slant, style.FontFace.ObliqueAngleDegrees);
                style.FontStyle = (style.FontStyle & ~(OfficeFontStyle.Bold | OfficeFontStyle.Italic)) | style.FontFace.ToStyle();
                break;
            case "font-stretch":
                if (!OfficeFontFaceCssParser.TryStretch(normalized, style.FontFace.StretchPercent, out double stretch)) { unsupported++; break; }
                style.FontFace = new OfficeFontFaceDescriptor(style.FontFace.Weight, stretch, style.FontFace.Slant, style.FontFace.ObliqueAngleDegrees);
                break;
            case "writing-mode":
                string writingMode = normalized.ToLowerInvariant();
                if (writingMode is "horizontal-tb" or "lr" or "lr-tb" or "rl" or "rl-tb") style.WritingMode = SvgWritingMode.HorizontalTb;
                else if (writingMode is "vertical-rl" or "tb" or "tb-rl") style.WritingMode = SvgWritingMode.VerticalRl;
                else if (writingMode is "vertical-lr" or "tb-lr") style.WritingMode = SvgWritingMode.VerticalLr;
                else if (writingMode == "sideways-rl") style.WritingMode = SvgWritingMode.SidewaysRl;
                else if (writingMode == "sideways-lr") style.WritingMode = SvgWritingMode.SidewaysLr;
                else unsupported++;
                break;
            case "text-orientation":
                string orientation = normalized.ToLowerInvariant();
                if (orientation == "mixed") style.TextOrientation = SvgTextOrientation.Mixed;
                else if (orientation == "upright") style.TextOrientation = SvgTextOrientation.Upright;
                else if (orientation == "sideways") style.TextOrientation = SvgTextOrientation.Sideways;
                else unsupported++;
                break;
            case "text-anchor":
                string anchor = normalized.ToLowerInvariant();
                if (anchor is "start" or "middle" or "end") style.TextAnchor = anchor;
                else unsupported++;
                break;
            case "direction":
                string direction = normalized.ToLowerInvariant();
                if (direction == "ltr") style.TextDirection = OfficeTextDirection.LeftToRight;
                else if (direction == "rtl") style.TextDirection = OfficeTextDirection.RightToLeft;
                else if (direction == "initial") style.TextDirection = OfficeTextDirection.LeftToRight;
                else if (direction is not "inherit" and not "unset") unsupported++;
                break;
            case "unicode-bidi":
                string bidi = normalized.ToLowerInvariant();
                if (bidi == "plaintext") {
                    style.PlaintextBidi = true;
                } else if (bidi is "initial" or "unset" or "normal") {
                    style.PlaintextBidi = false;
                } else if (bidi == "inherit") {
                    style.PlaintextBidi = style.InheritedPlaintextBidi;
                } else unsupported++;
                break;
            case "alignment-baseline":
                // Browsers place a text element by its alignment-baseline as they do by its dominant-baseline.
                if (normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase)) style.AlignmentBaseline = style.InheritedAlignmentBaseline;
                else if (normalized.ToLowerInvariant() is "auto" or "baseline" or "initial" or "unset") style.AlignmentBaseline = null;
                else if (TryParseSvgBaseline(normalized, out SvgDominantBaseline alignmentBaseline)) style.AlignmentBaseline = alignmentBaseline;
                else unsupported++;
                break;
            case "dominant-baseline":
                if (TryParseSvgBaseline(normalized, out SvgDominantBaseline dominantBaseline)) style.DominantBaseline = dominantBaseline;
                else unsupported++;
                break;
            case "baseline-shift":
                if (normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase)) break;
                if (normalized.Equals("initial", StringComparison.OrdinalIgnoreCase)
                    || normalized.Equals("unset", StringComparison.OrdinalIgnoreCase)) {
                    style.BaselineShift = default;
                    break;
                }
                if (!TryParseBaselineShift(normalized, out SvgBaselineShift baselineShift)) unsupported++;
                else style.BaselineShift = baselineShift;
                break;
            case "display":
                string display = normalized.ToLowerInvariant();
                if (display == "none") style.Displayed = false;
                else if (display is not "inline" and not "block" and not "contents" and not "list-item" and
                    not "inline-block" and not "table" and not "inline-table" and not "table-row" and
                    not "table-cell" and not "flex" and not "inline-flex" and not "grid" and not "inline-grid" and
                    not "inherit" and not "initial" and not "unset") unsupported++;
                break;
            case "visibility":
                if (normalized.Equals("hidden", StringComparison.OrdinalIgnoreCase) || normalized.Equals("collapse", StringComparison.OrdinalIgnoreCase)) {
                    style.VisibilityVisible = false;
                } else if (normalized.Equals("visible", StringComparison.OrdinalIgnoreCase) ||
                    normalized.Equals("initial", StringComparison.OrdinalIgnoreCase)) {
                    style.VisibilityVisible = true;
                } else if (!normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase) &&
                    !normalized.Equals("unset", StringComparison.OrdinalIgnoreCase)) unsupported++;
                break;
            case "transform":
            case "clip-path":
                // Resolved by the geometry/effect owners after the cascade has produced
                // the effective declaration for this element.
                break;
            case "filter":
                // Resolved at the element-group boundary after its complete source graphic exists.
                break;
            case "marker-start":
                style.MarkerStart = normalized.Equals("none", StringComparison.OrdinalIgnoreCase) ? null : normalized;
                break;
            case "marker-mid":
                style.MarkerMid = normalized.Equals("none", StringComparison.OrdinalIgnoreCase) ? null : normalized;
                break;
            case "marker-end":
                style.MarkerEnd = normalized.Equals("none", StringComparison.OrdinalIgnoreCase) ? null : normalized;
                break;
            case "font-variation-settings":
            case "font-feature-settings":
            case "font-language-override":
            case "font-palette":
                // The drawing text model does not retain these SVG selections. Tolerant import
                // reports the loss so strict vector consumers cannot silently accept a changed face.
                if (!normalized.Equals("normal", StringComparison.OrdinalIgnoreCase) &&
                    !normalized.Equals("initial", StringComparison.OrdinalIgnoreCase) &&
                    !normalized.Equals("inherit", StringComparison.OrdinalIgnoreCase) &&
                    !normalized.Equals("unset", StringComparison.OrdinalIgnoreCase)) unsupported++;
                break;
        }
    }

    private static void ApplyPaint(OfficeShape shape, in SvgPaintContext style) {
        shape.FillColor = style.Fill;
        shape.FillGradient = style.FillGradient;
        shape.FillRadialGradient = style.FillRadialGradient;
        shape.StrokeColor = style.Stroke;
        shape.StrokeGradient = style.StrokeGradient;
        shape.StrokeRadialGradient = style.StrokeRadialGradient;
        shape.StrokeWidth = style.StrokeWidth;
        shape.FillOpacity = style.FillOpacity * style.Opacity;
        shape.StrokeOpacity = style.StrokeOpacity * style.Opacity;
        shape.StrokeDashStyle = style.DashStyle;
        shape.SetStrokeDashArray(style.DashArray, style.DashOffset);
        shape.StrokeLineCap = style.LineCap;
        shape.StrokeLineJoin = style.LineJoin;
        shape.StrokeMiterLimit = style.MiterLimit;
        shape.FillRule = style.FillRule;
        shape.CrispEdges = style.CrispEdges;
    }

    private static void ApplyDeferredPaint(
        OfficeShape shape,
        in SvgPaintContext style,
        double shapeX,
        double shapeY,
        double viewportWidth,
        double viewportHeight,
        double viewX,
        double viewY,
        OfficeTransform elementTransform,
        ref int unsupported) {
        if (style.FillDeferredGradient != null) {
            if (style.FillDeferredGradient.TryCreateForShape(shape, shapeX, shapeY, viewportWidth, viewportHeight, viewX, viewY, elementTransform, out OfficeLinearGradient? linear, out OfficeRadialGradient? radial)) {
                shape.FillGradient = linear;
                shape.FillRadialGradient = radial;
            } else {
                unsupported++;
            }
        }
        if (style.StrokeDeferredGradient != null) {
            if (style.StrokeDeferredGradient.TryCreateForShape(shape, shapeX, shapeY, viewportWidth, viewportHeight, viewX, viewY, elementTransform, out OfficeLinearGradient? linear, out OfficeRadialGradient? radial)) {
                shape.StrokeGradient = linear;
                shape.StrokeRadialGradient = radial;
            } else {
                unsupported++;
            }
        }
    }

    private static double ReadLength(XElement element, string name) => TryLength(element, name, out double value) ? value : 0D;
    private static bool TryLength(XElement element, string name, out double value) => TrySvgLength(element.Attribute(name)?.Value, out value);

    private static double ReadViewportCoordinate(XElement element, string name, double origin, double extent) {
        string? text = element.Attribute(name)?.Value;
        if (!TryViewportLength(text, extent, out double value, out _)) return -origin;
        return value - origin;
    }

    private static double ReadViewportLength(XElement element, string name, double extent) =>
        TryViewportLength(element, name, extent, out double value) ? value : 0D;

    private static bool TryViewportLength(XElement element, string name, double extent, out double value) =>
        TryViewportLength(element.Attribute(name)?.Value, extent, out value, out _);

    private static bool TryViewportLength(string? text, double extent, out double value, out bool percentage) {
        value = 0D;
        percentage = false;
        if (string.IsNullOrWhiteSpace(text)) return false;
        string normalized = text!.Trim();
        percentage = normalized.EndsWith("%", StringComparison.Ordinal);
        if (percentage) {
            if (HasSeparatedSvgNumericSuffix(normalized, 1)) return false;
            normalized = normalized.Substring(0, normalized.Length - 1);
        } else {
            return TrySvgLength(normalized, out value);
        }
        if (!OfficeCssNumber.TryParse(normalized, out double parsed)) return false;
        value = parsed * extent / 100D;
        return !double.IsNaN(value) && !double.IsInfinity(value);
    }

    private static double ReadFirstLength(XElement element, string name) {
        string? value = element.Attribute(name)?.Value;
        if (string.IsNullOrWhiteSpace(value)) return 0D;
        int separator = value!.IndexOfAny(new[] { ' ', '\t', '\r', '\n', ',' });
        return TrySvgLength(separator < 0 ? value : value.Substring(0, separator), out double parsed) ? parsed : 0D;
    }

    /// <summary>Keeps paint, raster safety and content-safety decisions on the same positive font-length contract.</summary>
    private static bool TrySvgFontSize(string? value, out double result) =>
        (TrySvgLength(value, out result) || OfficeImageReader.TryParseSvgLength(value, out result)) && result > 0D;

    private static bool TrySvgLength(string? value, out double result) {
        result = 0D;
        if (string.IsNullOrWhiteSpace(value)) return false;
        string text = value!.Trim();
        int unitStart = text.Length;
        while (unitStart > 0 && char.IsLetter(text[unitStart - 1])) unitStart--;
        double scale = 1D;
        if (unitStart < text.Length) {
            if (HasSeparatedSvgNumericSuffix(text, text.Length - unitStart)) return false;
            scale = text.Substring(unitStart).ToLowerInvariant() switch {
                "px" => 1D,
                "pt" => 96D / 72D,
                "pc" => 16D,
                "in" => 96D,
                "cm" => 96D / 2.54D,
                "mm" => 96D / 25.4D,
                "q" => 96D / 101.6D,
                _ => double.NaN
            };
            if (double.IsNaN(scale)) return false;
            text = text.Substring(0, unitStart);
        }
        if (!OfficeCssNumber.TryParse(text, out result)) return false;
        result *= scale;
        return !double.IsNaN(result) && !double.IsInfinity(result);
    }

    private static bool TryUnit(string value, out double result) {
        string normalized = value.Trim();
        bool percentage = normalized.EndsWith("%", StringComparison.Ordinal);
        if (percentage) {
            if (HasSeparatedSvgNumericSuffix(normalized, 1)) {
                result = 0D;
                return false;
            }
            normalized = normalized.Substring(0, normalized.Length - 1);
        }
        if (!OfficeCssNumber.TryParse(normalized, out result)) return false;
        if (percentage) result /= 100D;
        result = Math.Max(0D, Math.Min(1D, result));
        return true;
    }

    private static bool HasSeparatedSvgNumericSuffix(string value, int suffixLength) =>
        value.Length <= suffixLength || char.IsWhiteSpace(value[value.Length - suffixLength - 1]);

    private static bool TryParseNumberList(string? value, out IReadOnlyList<double> values) =>
        TryParseNumberList(value, int.MaxValue, out values);

    private static bool TryParseSvgDashArray(string value, double percentageReference, out IReadOnlyList<double> values, double fontSize = 0D) {
        values = Array.Empty<double>();
        string[] tokens = value.Split(new[] { ' ', '\t', '\r', '\n', ',' }, StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length == 0 || tokens.Length > 256) return false;
        var result = new List<double>(tokens.Length);
        bool hasPositive = false;
        foreach (string token in tokens) {
            if (!TrySvgStrokeLength(token, percentageReference, out double length, fontSize) || length < 0D) return false;
            result.Add(length);
            hasPositive |= length > 0D;
        }
        if (!hasPositive) return false;
        values = result.AsReadOnly();
        return true;
    }

    private static bool IsZeroSvgDashArray(string value, double percentageReference, double fontSize) {
        string[] tokens = value.Split(new[] { ' ', '\t', '\r', '\n', ',' }, StringSplitOptions.RemoveEmptyEntries);
        return tokens.Length > 0 && tokens.Length <= 256 &&
            tokens.All(token => TrySvgStrokeLength(token, percentageReference, out double length, fontSize) && length == 0D);
    }

    private static bool TrySvgStrokeLength(string value, double percentageReference, out double result, double fontSize = 0D) {
        result = 0D;
        string normalized = value.Trim();
        if (normalized.EndsWith("%", StringComparison.Ordinal)) {
            if (HasSeparatedSvgNumericSuffix(normalized, 1)) return false;
            normalized = normalized.Substring(0, normalized.Length - 1);
            if (!OfficeCssNumber.TryParse(normalized, out double percentage)
                || double.IsNaN(percentageReference) || double.IsInfinity(percentageReference)) return false;
            result = percentage * percentageReference / 100D;
            return !double.IsNaN(result) && !double.IsInfinity(result);
        }
        return TrySvgLength(normalized, out result) || fontSize > 0D && TryTextPositionLength(normalized, percentageReference, fontSize, out result, out _);
    }

    private static double NormalizedSvgDiagonal(double width, double height) =>
        Math.Sqrt((width * width) + (height * height)) / Math.Sqrt(2D);

    private static bool TryParseNumberList(string? value, int maximumValues,
        out IReadOnlyList<double> values) =>
        TryParseNumberList(value, maximumValues, out values, out _);

    private static bool TryParseNumberList(string? value, int maximumValues,
        out IReadOnlyList<double> values, out bool limitExceeded) {
        var result = new List<double>(Math.Min(maximumValues, 16));
        values = result;
        limitExceeded = false;
        if (maximumValues <= 0 || string.IsNullOrWhiteSpace(value)) return false;
        int index = 0;
        int leadingWhitespaceStart = index;
        while (index < value!.Length && IsSvgNumberListWhitespace(value[index])) {
            index++;
            if (index - leadingWhitespaceStart > 128) {
                limitExceeded = true;
                return false;
            }
        }
        if (index >= value.Length || value[index] == ',') return false;
        while (index < value.Length) {
            if (result.Count >= maximumValues) {
                limitExceeded = true;
                return false;
            }
            int start = index;
            if (value[index] == '+' || value[index] == '-') index++;
            bool hasDigits = false;
            while (index < value.Length && value[index] >= '0' && value[index] <= '9') {
                hasDigits = true;
                index++;
                if (index - start > 128) {
                    limitExceeded = true;
                    return false;
                }
            }
            if (index < value.Length && value[index] == '.') {
                index++;
                while (index < value.Length && value[index] >= '0' && value[index] <= '9') {
                    hasDigits = true;
                    index++;
                    if (index - start > 128) {
                        limitExceeded = true;
                        return false;
                    }
                }
            }
            if (!hasDigits) return false;
            if (index < value.Length && (value[index] == 'e' || value[index] == 'E')) {
                index++;
                if (index < value.Length && (value[index] == '+' || value[index] == '-')) index++;
                int exponentStart = index;
                while (index < value.Length && value[index] >= '0' && value[index] <= '9') {
                    index++;
                    if (index - start > 128) {
                        limitExceeded = true;
                        return false;
                    }
                }
                if (index == exponentStart) return false;
            }
            if (index - start > 128) {
                limitExceeded = true;
                return false;
            }
            int length = index - start;
            if (length <= 0
                || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Substring(start, length), NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                || double.IsNaN(number)
                || double.IsInfinity(number)) return false;
            result.Add(number);

            int separatorStart = index;
            bool hasWhitespaceSeparator = false;
            while (index < value.Length && IsSvgNumberListWhitespace(value[index])) {
                hasWhitespaceSeparator = true;
                index++;
                if (index - separatorStart > 128) {
                    limitExceeded = true;
                    return false;
                }
            }
            if (index >= value.Length) return true;
            if (value[index] == ',') {
                index++;
                while (index < value.Length && IsSvgNumberListWhitespace(value[index])) {
                    index++;
                    if (index - separatorStart > 128) {
                        limitExceeded = true;
                        return false;
                    }
                }
                if (index >= value.Length || value[index] == ',') return false;
            } else if (!hasWhitespaceSeparator && value[index] is not ('-' or '+' or '.')) {
                return false;
            }
            if (index - separatorStart > 128) {
                limitExceeded = true;
                return false;
            }
        }
        return result.Count > 0;
    }

    private static bool IsSvgNumberListWhitespace(char character) =>
        character is ' ' or '\t' or '\r' or '\n';

    private partial struct SvgPaintContext {
        internal OfficeColor Color;
        internal OfficeColor? Fill;
        internal OfficeLinearGradient? FillGradient;
        internal OfficeRadialGradient? FillRadialGradient;
        internal SvgGradientDefinition? FillDeferredGradient;
        internal XElement? FillPattern;
        internal OfficeColor? Stroke;
        internal OfficeLinearGradient? StrokeGradient;
        internal OfficeRadialGradient? StrokeRadialGradient;
        internal SvgGradientDefinition? StrokeDeferredGradient;
        internal XElement? StrokePattern;
        internal double StrokeWidth;
        internal double Opacity;
        internal double FillOpacity;
        internal double StrokeOpacity;
        internal OfficeStrokeDashStyle DashStyle;
        internal IReadOnlyList<double> DashArray;
        internal double DashOffset;
        internal double DashPercentageReference;
        /// <summary>The font size of the outermost element, which rem lengths refer to.</summary>
        internal double RootFontSize;
        internal OfficeStrokeLineCap LineCap;
        internal OfficeStrokeLineJoin LineJoin;
        internal double MiterLimit;
        internal OfficeFillRule FillRule;
        internal bool CrispEdges;
        internal bool NearestNeighborImages;
        internal string FontFamily;
        /// <summary>The families of the picture, without the fallbacks added for drawing.</summary>
        internal string? AuthoredFontFamily;
        internal double FontSize;
        internal double InheritedFontSize;
        internal SvgTextSpacing LetterSpacing;
        internal SvgTextSpacing WordSpacing;
        internal SvgTextDecorationLine TextDecoration;
        internal SvgTextDecorationLine InheritedTextDecoration;
        internal SvgLineHeight LineHeight;
        internal OfficeFontStyle FontStyle;
        internal OfficeFontFaceDescriptor FontFace;
        internal string TextAnchor;
        internal OfficeTextDirection TextDirection;
        internal bool PlaintextBidi;
        internal bool InheritedPlaintextBidi;
        internal bool AncestorPlaintextBidi;
        internal SvgDominantBaseline DominantBaseline;
        /// <summary>The element's own alignment-baseline, which its children do not inherit.</summary>
        internal SvgDominantBaseline? AlignmentBaseline;
        internal SvgDominantBaseline? InheritedAlignmentBaseline;
        internal SvgBaselineShift BaselineShift;
        internal SvgWritingMode WritingMode;
        internal SvgTextOrientation TextOrientation;
        /// <summary>The paint of the shape or use element that shows this content, for context-fill and context-stroke.</summary>
        internal SvgResolvedPaint ContextFill, ContextStroke;
        internal SvgPaintAnchor? FillPatternAnchor, StrokePatternAnchor;
        /// <summary>The colors after a paint server reference.</summary>
        internal OfficeColor? FillFallback, StrokeFallback;
        /// <summary>The order of fill (f), stroke (s) and markers (m) where it is not the usual one.</summary>
        internal string? PaintOrder;
        internal bool FillFollowsColor, StrokeFollowsColor;
        /// <summary>True inside a clip path, where only the geometry counts.</summary>
        internal bool ClipContent;
        internal string? MarkerStart;
        internal string? MarkerMid;
        internal string? MarkerEnd;
        internal bool Displayed;
        internal bool VisibilityVisible;
        internal readonly bool Visible => Displayed && VisibilityVisible;

        internal void SetFill(SvgResolvedPaint paint) {
            Fill = paint.Color;
            FillGradient = paint.LinearGradient;
            FillRadialGradient = paint.RadialGradient;
            FillDeferredGradient = paint.DeferredGradient;
            FillPattern = paint.Pattern;
            FillPatternAnchor = paint.PatternAnchor;
        }

        internal void SetStroke(SvgResolvedPaint paint) {
            Stroke = paint.Color;
            StrokeGradient = paint.LinearGradient;
            StrokeRadialGradient = paint.RadialGradient;
            StrokeDeferredGradient = paint.DeferredGradient;
            StrokePattern = paint.Pattern;
            StrokePatternAnchor = paint.PatternAnchor;
        }

        internal static SvgPaintContext Default => CreateDefault("Arial");

        internal static SvgPaintContext CreateDefault(string fontFamily) => new SvgPaintContext {
            Color = OfficeColor.Black,
            Fill = OfficeColor.Black,
            Stroke = null,
            StrokeWidth = 1D,
            Opacity = 1D,
            FillOpacity = 1D,
            StrokeOpacity = 1D,
            DashStyle = OfficeStrokeDashStyle.Solid,
            DashArray = Array.Empty<double>(),
            LineCap = OfficeStrokeLineCap.Butt,
            LineJoin = OfficeStrokeLineJoin.Miter,
            MiterLimit = 4D,
            FillRule = OfficeFillRule.NonZero,
            FontFamily = fontFamily,
            InheritedFontSize = 16D,
            FontSize = 16D,
            RootFontSize = 16D,
            LineHeight = SvgLineHeight.Normal,
            FontStyle = OfficeFontStyle.Regular,
            FontFace = OfficeFontFaceDescriptor.Regular,
            TextAnchor = "start",
            TextDirection = OfficeTextDirection.LeftToRight,
            DominantBaseline = SvgDominantBaseline.Alphabetic,
            BaselineShift = default,
            WritingMode = SvgWritingMode.HorizontalTb,
            TextOrientation = SvgTextOrientation.Mixed,
            Displayed = true,
            VisibilityVisible = true
        };
    }

    private enum SvgWritingMode {
        HorizontalTb,
        VerticalRl,
        VerticalLr,
        SidewaysRl,
        SidewaysLr
    }

    private enum SvgTextOrientation {
        Mixed,
        Upright,
        Sideways
    }

    private enum SvgDominantBaseline {
        Mathematical,
        Alphabetic,
        Hanging,
        TextBeforeEdge,
        Middle,
        Central,
        TextAfterEdge
    }

    private enum SvgBaselineShiftBasis {
        Absolute,
        FontSize,
        LineHeight
    }

    private readonly struct SvgBaselineShift {
        internal SvgBaselineShift(double value, SvgBaselineShiftBasis basis) {
            Value = value;
            Basis = basis;
        }

        internal double Value { get; }
        internal SvgBaselineShiftBasis Basis { get; }

        internal double Resolve(double fontSize, double lineHeight) {
            if (Basis == SvgBaselineShiftBasis.FontSize) return Value * fontSize;
            if (Basis == SvgBaselineShiftBasis.LineHeight) return Value * lineHeight;
            return Value;
        }
    }

    private readonly struct SvgLineHeight {
        internal SvgLineHeight(double value, bool relativeToFontSize) {
            Value = value;
            RelativeToFontSize = relativeToFontSize;
        }

        internal double Value { get; }
        internal bool RelativeToFontSize { get; }
        internal double Resolve(double fontSize) => RelativeToFontSize ? Value * fontSize : Value;
        internal static SvgLineHeight Normal => new SvgLineHeight(1.2D, relativeToFontSize: true);
    }

    private static bool TryParseBaselineShift(string value, out SvgBaselineShift shift) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized == "baseline") {
            shift = default;
            return true;
        }
        if (normalized == "super") {
            shift = new SvgBaselineShift(0.6D, SvgBaselineShiftBasis.FontSize);
            return true;
        }
        if (normalized == "sub") {
            shift = new SvgBaselineShift(-0.2D, SvgBaselineShiftBasis.FontSize);
            return true;
        }
        if (normalized.EndsWith("%", StringComparison.Ordinal)
            && !HasSeparatedSvgNumericSuffix(normalized, 1)
            && OfficeCssNumber.TryParse(normalized.Substring(0, normalized.Length - 1), out double percentage)) {
            shift = new SvgBaselineShift(percentage / 100D, SvgBaselineShiftBasis.LineHeight);
            return true;
        }
        if (TryParseFontRelativeBaselineShift(normalized, out shift)) {
            return true;
        }
        if (TrySvgLength(normalized, out double length)) {
            shift = new SvgBaselineShift(length, SvgBaselineShiftBasis.Absolute);
            return true;
        }
        shift = default;
        return false;
    }

    private static bool TryParseFontRelativeBaselineShift(string value, out SvgBaselineShift shift) {
        double scale;
        string number;
        if (value.EndsWith("em", StringComparison.Ordinal)) {
            scale = 1D;
            number = value.Substring(0, value.Length - 2);
        } else if (value.EndsWith("ex", StringComparison.Ordinal) || value.EndsWith("ch", StringComparison.Ordinal)) {
            scale = 0.5D;
            number = value.Substring(0, value.Length - 2);
        } else {
            shift = default;
            return false;
        }

        if (HasSeparatedSvgNumericSuffix(value, 2)) {
            shift = default;
            return false;
        }

        if (!OfficeCssNumber.TryParse(number, out double multiplier)) {
            shift = default;
            return false;
        }

        shift = new SvgBaselineShift(multiplier * scale, SvgBaselineShiftBasis.FontSize);
        return true;
    }

    private static bool TryParseLineHeight(string value, double fontSize, out SvgLineHeight lineHeight) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized == "normal") {
            lineHeight = SvgLineHeight.Normal;
            return true;
        }
        if (normalized.EndsWith("%", StringComparison.Ordinal)
            && !HasSeparatedSvgNumericSuffix(normalized, 1)
            && OfficeCssNumber.TryParse(normalized.Substring(0, normalized.Length - 1), out double percentage)
            && percentage >= 0D) {
            lineHeight = new SvgLineHeight(fontSize * percentage / 100D, relativeToFontSize: false);
            return true;
        }
        if (OfficeCssNumber.TryParse(normalized, out double multiplier) && multiplier >= 0D) {
            lineHeight = new SvgLineHeight(multiplier, relativeToFontSize: true);
            return true;
        }
        if (TrySvgLength(normalized, out double length) && length >= 0D) {
            lineHeight = new SvgLineHeight(length, relativeToFontSize: false);
            return true;
        }
        lineHeight = default;
        return false;
    }
}
