using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// One SVG drawing written once as a Form XObject in drawing units (y-up, origin at the drawing's bottom left)
    /// and referenced from every placement. It owns its paint resources, so any page can draw it.
    /// </summary>
    private sealed class SvgFormXObject {
        internal SvgFormXObject(int sequence, double width, double height, string content,
            IReadOnlyList<PageGraphicsState> graphicsStates, IReadOnlyList<PageShading> shadings, IReadOnlyList<SvgFormGroup> groups) {
            ResourceName = "/Sv" + sequence.ToString(CultureInfo.InvariantCulture);
            Width = width;
            Height = height;
            Content = content;
            GraphicsStates = graphicsStates;
            Shadings = shadings;
            Groups = groups;
        }

        internal string ResourceName { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal string Content { get; }
        internal IReadOnlyList<PageGraphicsState> GraphicsStates { get; }
        internal IReadOnlyList<PageShading> Shadings { get; }
        /// <summary>The transparency groups its content draws by their tokens, each after the groups it uses itself.</summary>
        internal IReadOnlyList<SvgFormGroup> Groups { get; }
    }

    /// <summary>A transparency group of an SVG Form with its content, which the page it was captured on no longer holds.</summary>
    private readonly struct SvgFormGroup {
        internal SvgFormGroup(PageEffectGroup effect, string content) {
            Effect = effect;
            Content = content;
        }

        internal PageEffectGroup Effect { get; }
        internal string Content { get; }
    }

    /// <summary>The SVG Forms of one document, shared by its layout passes and running stories.</summary>
    private sealed class SvgFormRegistry {
        // Forms stay in memory until the document is written; past these bounds drawings are written inline.
        private const int MaximumForms = 1024;
        private const long MaximumContentLength = 32L * 1024L * 1024L;
        private readonly Dictionary<OfficeDrawing, SvgFormXObject?> _byDrawing = new();
        private readonly Dictionary<string, SvgFormXObject> _byContent = new(StringComparer.Ordinal);
        private long _contentLength;

        // Raster fallbacks by drawing and placed size, so a header or repeated picture is rasterized once
        // rather than per page and layout pass.
        private const int MaximumRasters = 64;
        private const long MaximumRasterBytes = 64L * 1024L * 1024L;
        private readonly Dictionary<(OfficeDrawing Drawing, long Width, long Height), PdfDocument.PreparedImage> _rasters = new();
        private long _rasterBytes;

        internal PdfDocument.PreparedImage GetOrAddRaster(OfficeDrawing drawing, double width, double height,
            Func<PdfDocument.PreparedImage> create) {
            var key = (drawing, (long)Math.Round(width * 100D), (long)Math.Round(height * 100D));
            if (_rasters.TryGetValue(key, out PdfDocument.PreparedImage cached)) return cached;
            PdfDocument.PreparedImage raster = create();
            long size = raster.Data.LongLength + (raster.PreparedStream?.Data.LongLength ?? 0L) +
                (raster.PreparedStream?.SoftMask?.Data.LongLength ?? 0L);
            if (_rasters.Count < MaximumRasters && _rasterBytes + size <= MaximumRasterBytes) {
                _rasters.Add(key, raster);
                _rasterBytes += size;
            }
            return raster;
        }

        private readonly Dictionary<OfficeDrawing, bool> _opaque = new();

        /// <summary>Whether a drawing leaves nothing of the page behind it visible, seen at the size of an icon.</summary>
        internal bool IsOpaque(OfficeDrawing drawing, CancellationToken cancellationToken) {
            if (_opaque.TryGetValue(drawing, out bool opaque)) return opaque;
            double scale = 64D / Math.Max(drawing.Width, drawing.Height);
            // The drawing covers only a part of the last pixel when its size is not a whole number of them.
            int width = (int)Math.Floor(drawing.Width * scale + 0.001D), height = (int)Math.Floor(drawing.Height * scale + 0.001D);
            if (width > 0 && height > 0) {
                try {
                    OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                        Scale = scale, Background = OfficeColor.Transparent, LimitRasterPaintWork = true, CancellationToken = cancellationToken
                    });
                    opaque = true;
                    for (int y = 0; y < height && opaque; y++)
                        for (int x = 0; x < width && opaque; x++) opaque = image.GetPixel(x, y).A == 255;
                } catch (Exception exception) when (exception is NotSupportedException or OfficeLimitExceededException) {
                    opaque = false;
                }
            }
            _opaque.Add(drawing, opaque);
            return opaque;
        }

        internal bool TryGet(OfficeDrawing drawing, out SvgFormXObject? form) => _byDrawing.TryGetValue(drawing, out form);

        /// <summary>Records the Form captured for a drawing, or that it has none, and returns the shared Form.</summary>
        internal SvgFormXObject? Register(OfficeDrawing drawing, double width, double height, string? content,
            IReadOnlyList<PageGraphicsState> graphicsStates, IReadOnlyList<PageShading> shadings, IReadOnlyList<SvgFormGroup> groups) {
            SvgFormXObject? form = null;
            if (content != null) {
                // Equal SVG parsed from different arrays draws identically; share one Form for it.
                string key = BuildContentKey(width, height, content, graphicsStates, shadings, groups);
                long length = content.Length + groups.Sum(group => (long)group.Content.Length);
                if (!_byContent.TryGetValue(key, out form) &&
                    _byContent.Count < MaximumForms && _contentLength + length <= MaximumContentLength) {
                    form = new SvgFormXObject(_byContent.Count + 1, width, height, content, graphicsStates, shadings, groups);
                    _byContent.Add(key, form);
                    _contentLength += length;
                }
            }
            if (_byDrawing.Count < MaximumForms * 4) _byDrawing[drawing] = form;
            return form;
        }

        private static string BuildContentKey(double width, double height, string content,
            IReadOnlyList<PageGraphicsState> graphicsStates, IReadOnlyList<PageShading> shadings, IReadOnlyList<SvgFormGroup> groups) {
            var key = new StringBuilder(content.Length + 64);
            key.Append(width.ToString("R", CultureInfo.InvariantCulture)).Append(' ')
                .Append(height.ToString("R", CultureInfo.InvariantCulture)).Append('\n');
            foreach (PageGraphicsState state in graphicsStates) {
                key.Append(state.Name).Append(' ').Append(state.FillOpacity.ToString("R", CultureInfo.InvariantCulture)).Append(' ')
                    .Append(state.StrokeOpacity.ToString("R", CultureInfo.InvariantCulture)).Append(' ').Append(state.BlendMode).Append('\n');
            }
            foreach (PageShading shading in shadings) {
                key.Append(shading.Name).Append(shading.IsRadial ? " R " : " A ").Append(shading.SpreadMode).Append(' ')
                    .Append(shading.ColorInterpolation).Append(shading.InterpolateAlphaSeparately ? " s" : " j")
                    .Append(shading.IsOpacityData ? " o " : " c ").Append(shading.OutsideColor?.ToString() ?? "-");
                foreach (double value in new[] { shading.X0, shading.Y0, shading.R0, shading.X1, shading.Y1, shading.R1,
                    shading.AlphaLeft, shading.AlphaBottom, shading.AlphaRight, shading.AlphaTop }) {
                    key.Append(' ').Append(value.ToString("R", CultureInfo.InvariantCulture));
                }
                foreach (OfficeGradientStop stop in shading.Stops) {
                    key.Append(' ').Append(stop.Offset.ToString("R", CultureInfo.InvariantCulture)).Append(':').Append(stop.Color.ToString());
                }
                key.Append('\n');
            }
            foreach (SvgFormGroup group in groups) {
                PageEffectGroup effect = group.Effect;
                key.Append(effect.Token).Append(effect.GraphicsStateName ?? "-").Append(effect.IsOpacityData ? " o" : " c")
                    .Append(effect.SoftMask == null ? " -" : effect.SoftMask.Token).Append(effect.SoftMaskMode);
                OfficeTransform transform = effect.Transform;
                foreach (double value in new[] { transform.M11, transform.M12, transform.M21, transform.M22, transform.OffsetX, transform.OffsetY,
                    effect.BoundsLeft, effect.BoundsBottom, effect.BoundsRight, effect.BoundsTop }) {
                    key.Append(' ').Append(value.ToString("R", CultureInfo.InvariantCulture));
                }
                key.Append('\n').Append(group.Content).Append('\n');
            }
            return key.Append(content).ToString();
        }
    }

    // Writer placeholders for page objects (inline images, effect groups) all start with this comment.
    private const string InlinePlaceholderMarker = "%OIMO_";

    /// <summary>Returns whether content written for an SVG drawing can stand alone in a Form XObject.</summary>
    private static bool IsSelfContainedSvgFormContent(string content) {
        // Only path, colour, state and shading operators may appear: no text, marked content,
        // XObjects or writer placeholders, whose resources and structure belong to a page.
        // Only transparency groups have placeholders the Form resolves itself.
        for (int at = content.IndexOf(InlinePlaceholderMarker, StringComparison.Ordinal); at >= 0;
            at = content.IndexOf(InlinePlaceholderMarker, at + 1, StringComparison.Ordinal)) {
            if (at == 0 || string.CompareOrdinal(content, at - 1, InlineEffectGroupTokenPrefix, 0, InlineEffectGroupTokenPrefix.Length) != 0) return false;
        }
        int index = 0;
        while (index < content.Length) {
            while (index < content.Length && IsPdfWhiteSpace(content[index])) index++;
            int start = index;
            while (index < content.Length && !IsPdfWhiteSpace(content[index])) index++;
            int length = index - start;
            if (length == 0) continue;
            char first = content[start];
            if (first == '(' || first == '<') return false;
            if (length == 2 && (Matches(content, start, "BT") || Matches(content, start, "Do") || Matches(content, start, "BI") ||
                Matches(content, start, "MP") || Matches(content, start, "Tf") || Matches(content, start, "BX") ||
                Matches(content, start, "DP"))) return false;
            if (length == 3 && (Matches(content, start, "BDC") || Matches(content, start, "BMC") || Matches(content, start, "EMC"))) return false;
        }
        return true;

        static bool Matches(string text, int start, string value) => string.CompareOrdinal(text, start, value, 0, value.Length) == 0;
    }

    private static bool IsPdfWhiteSpace(char value) => value is ' ' or '\n' or '\r' or '\t' or '\f' or '\0';

    /// <summary>Returns whether a drawing consists only of shapes and groups of them, which a self-contained Form can draw.</summary>
    private static bool IsSvgFormCandidate(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingShape) continue;
            if (element is OfficeDrawingGroup group && group.ActualText == null && IsSvgFormCandidate(group.InnerDrawing)) continue;
            if (element is OfficeDrawingEffectGroup effect && IsSvgFormCandidate(effect.InnerDrawing) &&
                (effect.SoftMask == null || IsSvgFormCandidate(effect.SoftMask.InnerDrawing))) continue;
            return false;
        }
        return true;
    }

    /// <summary>Writes shading objects and their alpha and pad helpers, adding them to the given resource lists.</summary>
    private static void AddShadingResources(IList<byte[]> objects, IEnumerable<PageShading> pageShadings,
        PdfPrintColorTransform? shadingColorTransform, List<(string Name, int Id)> graphicsStates,
        List<(string Name, int Id)> xobjects, List<(string Name, int Id)> shadings, bool opaque, CancellationToken cancellationToken) {
        foreach (PageShading shading in pageShadings) {
            PdfPrintColorTransform? resourceColorTransform = shading.IsOpacityData ? null : shadingColorTransform;
            int shadingId;
            if (shading.SpreadMode != OfficeGradientSpreadMode.Pad) {
                shadingId = AddRadialSpreadShading(objects, shading, alphaOnly: false, resourceColorTransform);
            } else {
                string shadingObject = shading.IsRadial
                    ? PdfVisualResourceDictionaryBuilder.BuildRadialShadingObject(
                        shading.X0,
                        shading.Y0,
                        shading.R0,
                        shading.X1,
                        shading.Y1,
                        shading.R1,
                        shading.Stops,
                        resourceColorTransform, colorInterpolation: shading.ColorInterpolation,
                        interpolateAlphaSeparately: shading.InterpolateAlphaSeparately,
                        functionReferenceResolver: body => PdfSyntaxEscaper.IndirectReference(AddObject(objects, body)))
                    : PdfVisualResourceDictionaryBuilder.BuildAxialShadingObject(
                        shading.X0,
                        shading.Y0,
                        shading.X1,
                        shading.Y1,
                        shading.Stops,
                        resourceColorTransform, colorInterpolation: shading.ColorInterpolation,
                        interpolateAlphaSeparately: shading.InterpolateAlphaSeparately,
                        functionReferenceResolver: body => PdfSyntaxEscaper.IndirectReference(AddObject(objects, body)));
                shadingId = AddObject(objects, shadingObject);
            }
            shadings.Add(("/" + shading.Name, shadingId));
            AddGradientAlphaResources(objects, shading, graphicsStates);
            AddRadialPadResources(objects, shading, shadingId, xobjects, resourceColorTransform, opaque, cancellationToken);
        }
    }

    /// <summary>Writes an SVG Form with its own paint resources and returns its object number.</summary>
    private static int AddSvgFormXObject(IList<byte[]> objects, SvgFormXObject form,
        PdfPrintColorTransform? colorTransform, bool opaque, CancellationToken cancellationToken) {
        var graphicsStates = new List<(string Name, int Id)>();
        foreach (PageGraphicsState state in form.GraphicsStates) {
            int stateId = AddObject(objects, PdfVisualResourceDictionaryBuilder.BuildExtGStateObject(state.FillOpacity, state.StrokeOpacity, state.BlendMode));
            graphicsStates.Add(("/" + state.Name, stateId));
        }
        var xobjects = new List<(string Name, int Id)>();
        var shadings = new List<(string Name, int Id)>();
        AddShadingResources(objects, form.Shadings, colorTransform, graphicsStates, xobjects, shadings, opaque, cancellationToken);
        PageEffectGroup[] groups = form.Groups.Select(group => group.Effect).ToArray();
        Dictionary<string, int>? groupIndexes = IndexInlineEffectGroupTokens(groups);
        for (int index = 0; index < groups.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PageEffectGroup group = groups[index];
            AddEffectMaskState(objects, group, index, graphicsStates);
            string groupContent = ReplaceInlineEffectGroupTokens(form.Groups[index].Content, groups, index, groupIndexes);
            if (colorTransform != null && !group.IsOpacityData) groupContent = colorTransform.NormalizeGeneratedContent(groupContent, cancellationToken);
            HashSet<string> names = CollectPdfResourceNames(groupContent);
            byte[] groupBytes = PdfEncoding.Latin1GetBytes(groupContent);
            string groupDictionary = PdfTransparencyGroupDictionaryBuilder.BuildStreamDictionary(
                group.BoundsLeft, group.BoundsBottom, group.BoundsRight, group.BoundsTop, groupBytes.Length,
                Array.Empty<(string Name, int Id)>(), FilterPdfResources(names, xobjects), FilterPdfResources(names, graphicsStates),
                FilterPdfResources(names, shadings), deviceRgbColorSpace: group.IsOpacityData);
            group.Name = "/Fx" + (index + 1).ToString(CultureInfo.InvariantCulture);
            group.ObjectId = AddStreamObject(objects, groupDictionary, groupBytes);
            xobjects.Add((group.Name, group.ObjectId));
        }
        string content = ReplaceInlineEffectGroupTokens(form.Content, groups, groups.Length, groupIndexes);
        if (colorTransform != null) content = colorTransform.NormalizeGeneratedContent(content, cancellationToken);
        byte[] contentBytes = PdfEncoding.Latin1GetBytes(content);
        var resources = new StringBuilder();
        PdfPageDictionaryBuilder.AppendResourcePart(resources, "XObject", FilterPdfResources(content, xobjects));
        PdfPageDictionaryBuilder.AppendResourcePart(resources, "ExtGState", FilterPdfResources(content, graphicsStates));
        PdfPageDictionaryBuilder.AppendResourcePart(resources, "Shading", FilterPdfResources(content, shadings));
        string dictionary = "<< /Type /XObject /Subtype /Form /FormType 1 /BBox [0 0 " +
            PdfNumberFormatter.Precise(form.Width) + " " + PdfNumberFormatter.Precise(form.Height) +
            // Groups composite with the picture they belong to, not with the page behind it.
            "]" + (groups.Length > 0 ? " /Group << /S /Transparency /I true /K false >>" : string.Empty) +
            " /Resources <<" + resources + " >> /Length " + contentBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>";
        return AddStreamObject(objects, dictionary, contentBytes);
    }

    /// <summary>Writes the graphics state that applies a group's soft mask, whose own Form is already written.</summary>
    private static void AddEffectMaskState(IList<byte[]> objects, PageEffectGroup effect, int effectIndex, List<(string Name, int Id)> graphicsStates) {
        if (effect.SoftMask == null) return;
        bool luminosityMask = effect.SoftMaskMode == OfficeSoftMaskMode.Luminosity;
        int maskStateId = AddObject(objects, "<< /Type /ExtGState /ca 1 /CA 1 /BM /Normal /SMask << /S /" +
            (luminosityMask ? "Luminosity" : "Alpha") + " /G " +
            effect.SoftMask.ObjectId.ToString(CultureInfo.InvariantCulture) + " 0 R" +
            (luminosityMask ? " /BC [0 0 0]" : string.Empty) + " >> >>");
        effect.MaskGraphicsStateName = "GM" + (effectIndex + 1).ToString(CultureInfo.InvariantCulture);
        graphicsStates.Add(("/" + effect.MaskGraphicsStateName, maskStateId));
    }
}
