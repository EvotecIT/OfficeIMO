using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>Describes the managed renderer's treatment of a PDF feature.</summary>
public enum PdfRenderSupportLevel {
    /// <summary>The feature is projected without a known intentional simplification.</summary>
    Supported,
    /// <summary>The feature is projected with a documented simplification.</summary>
    Simplified,
    /// <summary>The feature is skipped because the managed renderer does not implement it.</summary>
    Unsupported
}

/// <summary>One stable entry in the generated managed-renderer capability manifest.</summary>
public sealed class PdfRenderCapability {
    internal PdfRenderCapability(string id, string category, string feature, PdfRenderSupportLevel supportLevel, string message) {
        Id = id;
        Category = category;
        Feature = feature;
        SupportLevel = supportLevel;
        Message = message;
    }

    /// <summary>Stable machine-readable capability and diagnostic identifier.</summary>
    public string Id { get; }
    /// <summary>Broad capability category.</summary>
    public string Category { get; }
    /// <summary>PDF feature, operator, or resource covered by this entry.</summary>
    public string Feature { get; }
    /// <summary>Current managed-renderer support level.</summary>
    public PdfRenderSupportLevel SupportLevel { get; }
    /// <summary>Stable explanation of the renderer behavior.</summary>
    public string Message { get; }
}

/// <summary>A page-specific rendering decision or fidelity limitation.</summary>
public sealed class PdfRenderCapabilityDiagnostic {
    internal PdfRenderCapabilityDiagnostic(PdfRenderCapability capability, string? subject = null,
        PdfStandardFont? standardFont = null) {
        Capability = capability;
        Subject = subject;
        StandardFont = standardFont;
    }

    /// <summary>Manifest entry that defines this diagnostic.</summary>
    public PdfRenderCapability Capability { get; }
    /// <summary>Stable capability identifier.</summary>
    public string Code => Capability.Id;
    /// <summary>Support level associated with the diagnostic.</summary>
    public PdfRenderSupportLevel SupportLevel => Capability.SupportLevel;
    /// <summary>Typed fidelity impact associated with the support level.</summary>
    public OfficeConversionLossKind LossKind => SupportLevel switch {
        PdfRenderSupportLevel.Simplified => OfficeConversionLossKind.Approximation,
        PdfRenderSupportLevel.Unsupported => OfficeConversionLossKind.Omission,
        _ => OfficeConversionLossKind.None
    };
    /// <summary>Operator or resource name that triggered this occurrence, when available.</summary>
    public string? Subject { get; }
    /// <summary>
    /// True when a font substitution replaces one of the 14 standard PDF fonts, which a document may legitimately leave
    /// unembedded and every viewer draws with an installed equivalent. False for other substitutions, where the
    /// document's own font program could not be used.
    /// </summary>
    public bool IsStandardFontSubstitution => StandardFont.HasValue;
    // The exact standard face the PDF requested, including its bold and italic style.
    internal PdfStandardFont? StandardFont { get; }
    /// <summary>Human-readable diagnostic text.</summary>
    public string Message => string.IsNullOrWhiteSpace(Subject)
        ? Capability.Message
        : Capability.Message + " Subject: " + Subject + ".";
}

/// <summary>Generated manifest for the dependency-free managed PDF page renderer.</summary>
public sealed class PdfRenderCapabilityManifest {
    private readonly string _schema = "officeimo.pdf.render-capabilities.v1";

    internal PdfRenderCapabilityManifest(IReadOnlyList<PdfRenderCapability> entries) {
        Entries = entries;
    }

    /// <summary>Schema identifier for serialized manifests.</summary>
    public string Schema => _schema;
    /// <summary>Capabilities in stable identifier order.</summary>
    public IReadOnlyList<PdfRenderCapability> Entries { get; }

    /// <summary>Serializes the generated manifest without adding a JSON runtime dependency.</summary>
    public string ToJson() {
        var builder = new StringBuilder(2048);
        builder.Append("{\"schema\":\"").Append(Schema).Append("\",\"entries\":[");
        for (int i = 0; i < Entries.Count; i++) {
            if (i > 0) builder.Append(',');
            PdfRenderCapability entry = Entries[i];
            builder.Append("{\"id\":\"").Append(EscapeJson(entry.Id))
                .Append("\",\"category\":\"").Append(EscapeJson(entry.Category))
                .Append("\",\"feature\":\"").Append(EscapeJson(entry.Feature))
                .Append("\",\"supportLevel\":\"").Append(entry.SupportLevel)
                .Append("\",\"message\":\"").Append(EscapeJson(entry.Message)).Append("\"}");
        }

        return builder.Append("]}").ToString();
    }

    private static string EscapeJson(string value) {
        var builder = new StringBuilder(value.Length + 8);
        for (int i = 0; i < value.Length; i++) {
            char character = value[i];
            switch (character) {
                case '"': builder.Append("\\\""); break;
                case '\\': builder.Append("\\\\"); break;
                case '\b': builder.Append("\\b"); break;
                case '\f': builder.Append("\\f"); break;
                case '\n': builder.Append("\\n"); break;
                case '\r': builder.Append("\\r"); break;
                case '\t': builder.Append("\\t"); break;
                default:
                    if (character < 0x20) builder.Append("\\u").Append(((int)character).ToString("x4", System.Globalization.CultureInfo.InvariantCulture));
                    else builder.Append(character);
                    break;
            }
        }

        return builder.ToString();
    }
}

/// <summary>Stable capability registry shared by the manifest and per-page diagnostics.</summary>
internal static class PdfRenderCapabilities {
    internal static bool HasIncompleteVisualProjection(IReadOnlyList<PdfRenderCapabilityDiagnostic> diagnostics) =>
        diagnostics.Any(diagnostic => diagnostic.SupportLevel != PdfRenderSupportLevel.Supported &&
            (diagnostic.Code != FontSubstitutionId || !diagnostic.IsStandardFontSubstitution));

    internal const string TextClippingId = "render.text.clip-simplified";
    internal const string UnresolvedGlyphId = "render.text.glyph-unresolved";
    internal const string UnknownOperatorId = "render.operator.unsupported";
    internal const string RenderingIntentId = "render.operator.rendering-intent";
    internal const string FlatnessId = "render.operator.flatness-simplified";
    internal const string MarkedPointId = "render.operator.marked-point-simplified";
    internal const string Type3MetricsId = "render.operator.type3-metrics-unsupported";
    internal const string FontSubstitutionId = "render.resource.font-substitution";
    internal const string Type3FontSubstitutionId = "render.resource.font-type3-substitution";
    internal const string CffFontSubstitutionId = "render.resource.font-cff-substitution";
    internal const string ColorSpaceId = "render.resource.colorspace-unsupported";
    internal const string IccColorSpaceId = "render.colorspace.icc";
    internal const string IccOutputIntentId = "render.colorspace.icc-output-intent";
    internal const string UnsupportedIccOutputIntentId = "render.colorspace.icc-output-intent-unsupported";
    internal const string OutputIntentTransparencyId = "render.colorspace.icc-output-intent-post-composition";
    internal const string TilingPatternId = "render.resource.tiling-pattern";
    internal const string BlendModeId = "render.resource.blend-mode";
    internal const string SoftMaskId = "render.resource.soft-mask";
    internal const string UnsupportedTilingPatternId = "render.resource.tiling-pattern-unsupported";
    internal const string UnsupportedShadingId = "render.resource.shading-unsupported";
    internal const string UnsupportedBlendModeId = "render.resource.blend-mode-unsupported";
    internal const string UnsupportedSoftMaskId = "render.resource.soft-mask-unsupported";
    internal const string KnockoutGroupId = "render.resource.knockout-group-simplified";
    internal const string XObjectId = "render.resource.xobject-unsupported";
    internal const string FormNestingStackId = "render.resource.form-nesting-stack-limit";
    internal const string RasterWorkLimitId = "render.raster.element-work-limit";
    internal const string SynthesizedAnnotationAppearanceId = "render.annotation.appearance-synthesized";
    internal const string AnnotationTextId = "render.annotation.text-without-font";
    internal const string AnnotationAppearanceId = "render.resource.annotation-appearance-missing";
    internal const string UnsupportedImageId = "render.resource.image-unsupported";

    private static readonly IReadOnlyList<PdfRenderCapability> Registry = BuildRegistry();
    private static readonly Dictionary<string, PdfRenderCapability> ById = Registry.ToDictionary(static entry => entry.Id, StringComparer.Ordinal);
    private static readonly PdfRenderCapabilityManifest GeneratedManifest = new PdfRenderCapabilityManifest(Registry);

    /// <summary>Current generated renderer capability manifest.</summary>
    public static PdfRenderCapabilityManifest Current => GeneratedManifest;

    internal static PdfRenderCapability Get(string id) => ById[id];

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfRenderCapability> BuildRegistry() {
        var entries = new[] {
            Entry("render.annotation.appearance", "annotation", "Annotation appearance streams", PdfRenderSupportLevel.Supported, "Annotation appearance streams are projected when present."),
            Entry(SynthesizedAnnotationAppearanceId, "annotation", "Synthesized annotation appearances", PdfRenderSupportLevel.Simplified, "A bounded appearance was synthesized from supported annotation geometry and style, or from a form field's value, default appearance and border colours, because the annotation did not provide a usable appearance stream or the AcroForm sets NeedAppearances."),
            Entry(AnnotationTextId, "annotation", "Free text without an installed font", PdfRenderSupportLevel.Unsupported, "The free text annotation has no appearance stream, and no installed font can show some of its characters, so they are left out."),
            Entry(AnnotationAppearanceId, "annotation", "Annotations without appearance streams", PdfRenderSupportLevel.Unsupported, "The annotation is skipped because it has no usable appearance stream."),
            Entry("render.colorspace.device", "color", "DeviceGray, DeviceRGB, and DeviceCMYK", PdfRenderSupportLevel.Supported, "Device color spaces are projected to shared Drawing colors."),
            Entry("render.colorspace.calibrated", "color", "CalGray, CalRGB, and Lab color spaces", PdfRenderSupportLevel.Simplified, "Calibrated colors are projected through managed device-color approximations."),
            Entry(IccOutputIntentId, "color", "ICC destination output intents", PdfRenderSupportLevel.Supported, "Catalog destination profiles with bounded RGB matrix/TRC or RGB/CMYK B2A0/B2A1/B2A2 mBA output transforms are soft-proofed through the shared managed color engine; explicit transparency is composed before relative-colorimetric destination soft proofing."),
            Entry(UnsupportedIccOutputIntentId, "color", "Unsupported ICC destination output intent", PdfRenderSupportLevel.Simplified, "The catalog output intent is retained for inspection, but its destination profile is malformed or outside the managed output-transform contract, so page colors are rendered without output-profile soft proofing."),
            Entry(OutputIntentTransparencyId, "color", "Post-composition output intent with explicit PDF transparency", PdfRenderSupportLevel.Supported, "The page is composited in authored color over its page backdrop, then soft-proofed through the supported destination profile using relative colorimetry. SVG embeds a bounded raster surface. Other transparency limitations retain their own diagnostics."),
            Entry(IccColorSpaceId, "color", "Unsupported ICCBased profile fallback", PdfRenderSupportLevel.Simplified, "ICCBased colors whose embedded profile is unsupported use their declared alternate or component-count device fallback."),
            Entry("render.colorspace.indexed-content", "color", "Indexed content-paint color spaces", PdfRenderSupportLevel.Supported, "Bounded Indexed palettes are projected for path, text, pattern, and nested-form painting."),
            Entry("render.colorspace.indexed-image", "color", "Indexed image color spaces", PdfRenderSupportLevel.Supported, "Indexed image palettes are decoded and projected through shared Drawing images."),
            Entry("render.colorspace.alternate", "color", "Separation, DeviceN, and NChannel alternate color spaces", PdfRenderSupportLevel.Supported, "Bounded exponential and identity calculator tint transforms are projected through their declared alternate color space."),
            Entry(ColorSpaceId, "color", "Unsupported or malformed content-paint color space", PdfRenderSupportLevel.Unsupported, "The selected content-paint color space cannot be projected within the managed renderer's bounded color contract."),
            Entry("render.text.outline-stroke", "text", "Solid and dashed glyph-outline strokes", PdfRenderSupportLevel.Simplified, "Text rendering modes 1, 2, 5 and 6 retain glyph-outline stroke colors, widths, dash arrays and phase. Widths and dash distances use scalar CTM normalization; non-uniform affine text-stroke geometry remains approximate."),
            Entry("render.text.clip", "text", "Text clipping rendering modes 4 to 7", PdfRenderSupportLevel.Supported, "The glyph outlines of a text object clip later paths, images, shadings, forms and text until the graphics state is restored."),
            Entry(UnresolvedGlyphId, "text", "Characters of a font that is not embedded and names no Unicode value for them", PdfRenderSupportLevel.Unsupported, "Neither an embedded font nor a Unicode value says what these characters look like, so they are left out and the text around them keeps its place."),
            Entry(TextClippingId, "text", "Text clipping without usable glyph outlines", PdfRenderSupportLevel.Simplified, "Paint is clipped to the frames of the clipping text, not to its glyph shapes, because the runs have no usable font outline or the page exceeds the clip path limit."),
            Entry("render.content.path", "operator", "Path construction, painting, clipping, and graphics-state operators", PdfRenderSupportLevel.Supported, "Core path and graphics-state operators are projected."),
            Entry(FlatnessId, "operator", "i flatness operator", PdfRenderSupportLevel.Simplified, "The flatness value is accepted but the shared Drawing renderer selects its own curve tolerance."),
            Entry(MarkedPointId, "operator", "MP and DP marked-point operators", PdfRenderSupportLevel.Simplified, "Marked-point metadata has no visual projection and is ignored."),
            Entry(RenderingIntentId, "operator", "ri and image rendering intents", PdfRenderSupportLevel.Supported, "Perceptual, relative colorimetric, saturation, and absolute colorimetric intents select authored ICC transforms and propagate through graphics state, nested forms, text, color-managed DCT/JPEG and other normalized images, indexed palettes, output-intent soft proofing, shadings, tiling patterns, and soft-mask groups."),
            Entry(Type3MetricsId, "operator", "d0 and d1 Type 3 glyph metric operators", PdfRenderSupportLevel.Simplified, "Type 3 glyph metric operators are accepted inside bounded glyph programs; text advances use the font Widths contract."),
            Entry(UnknownOperatorId, "operator", "Unknown content-stream operator", PdfRenderSupportLevel.Unsupported, "The content-stream operator is not recognized by the managed renderer and is skipped."),
            Entry("render.resource.extgstate-alpha", "resource", "ExtGState alpha, line width, dash, cap, and join", PdfRenderSupportLevel.Supported, "Supported ExtGState painting values are projected."),
            Entry(BlendModeId, "resource", "ExtGState blend modes", PdfRenderSupportLevel.Supported, "Standard separable and nonseparable blend modes are projected through shared Drawing effect groups."),
            Entry(UnsupportedBlendModeId, "resource", "Unknown ExtGState blend mode", PdfRenderSupportLevel.Unsupported, "The declared blend mode is not recognized by the managed renderer."),
            Entry("render.resource.embedded-truetype", "resource", "Embedded TrueType and TrueType-outline OpenType fonts", PdfRenderSupportLevel.Supported, "Supported embedded font programs are retained in the shared Drawing scene and used for managed glyph rendering."),
            Entry("render.resource.font-type3", "resource", "Type 3 vector, image, pattern, and isolated-group glyph programs", PdfRenderSupportLevel.Supported, "Bounded Type 3 vector, normalized raster-image, colored pattern, standard blend/soft-mask, and isolated non-knockout transparency-group programs with explicit DeviceRGB blending color spaces are projected with their font matrix, text transform, clipping, paint type, resources, and page paint order."),
            Entry(CffFontSubstitutionId, "resource", "Unreadable or unsupported embedded Type 1 and CFF font programs", PdfRenderSupportLevel.Simplified, "Text is decoded and positioned through a mapped system font when a Type 1 or CFF program cannot be read or its FontMatrix includes rotation, shear, translation, reflection, or unequal axis scales. Embedded outline rendering supports positive uniform FontMatrix scales."),
            Entry(FontSubstitutionId, "resource", "Missing or unsupported PDF font programs", PdfRenderSupportLevel.Simplified, "Text is decoded and positioned, but glyph outlines are rendered through a mapped system font when no readable embedded TrueType, CFF, or Type 1 program is available."),
            Entry(Type3FontSubstitutionId, "resource", "Malformed or unsupported Type 3 font glyph programs", PdfRenderSupportLevel.Simplified, "The Type 3 font dictionary or a requested glyph program has malformed or unsupported parts. Its other paint is drawn where it can be read; otherwise the text is positioned through a mapped system font."),
            Entry(SoftMaskId, "resource", "ExtGState soft masks", PdfRenderSupportLevel.Supported, "Alpha and luminosity Form XObject soft masks are projected through shared Drawing vector masks."),
            Entry(KnockoutGroupId, "resource", "Knockout transparency groups", PdfRenderSupportLevel.Simplified, "Raster output composites each element of a knockout group (/K true) with the group's initial backdrop. SVG output paints the group as an ordinary one: each element blends with the elements painted before it."),
            Entry(UnsupportedSoftMaskId, "resource", "Unsupported ExtGState soft mask", PdfRenderSupportLevel.Unsupported, "The soft mask does not contain a usable transparency-group Form XObject."),
            Entry("render.resource.form-xobject", "resource", "Form XObjects", PdfRenderSupportLevel.Supported, "Form XObjects are recursively projected with bounded nesting."),
            Entry(FormNestingStackId, "resource", "Form XObjects nested beyond the available call stack", PdfRenderSupportLevel.Unsupported, "A Form XObject or transparency group nested too deeply for the current thread's stack is skipped; the rest of the page renders."),
            Entry(RasterWorkLimitId, "raster", "Elements beyond the raster coverage-work limit", PdfRenderSupportLevel.Unsupported, "An element whose coverage work exceeds the rasterizer's per-element limit is omitted, or left partly painted; the rest of the page renders."),
            Entry("render.resource.image-xobject", "resource", "Image XObjects and inline images", PdfRenderSupportLevel.Supported, "Decoded image resources are projected through shared Drawing image elements."),
            Entry(UnsupportedImageId, "resource", "Unsupported image encoding", PdfRenderSupportLevel.Unsupported, "The image uses a filter or encoded feature outside the managed decoders, such as JBIG2 colour extensions, or its JBIG2 segments are malformed; the image is omitted."),
            Entry("render.resource.shading-pattern", "resource", "Axial and radial shading patterns", PdfRenderSupportLevel.Supported, "Supported axial and radial shadings are projected to shared Drawing gradients."),
            Entry("render.resource.function-shading", "resource", "Direct function-based shading", PdfRenderSupportLevel.Supported, "Bounded two-input functions are sampled at the requested export resolution with page-wide pixel and evaluation-work limits. Function-based shading patterns are unsupported."),
            Entry(UnsupportedShadingId, "resource", "Unsupported shading", PdfRenderSupportLevel.Unsupported, "The invoked shading is malformed or uses a color or function contract outside the bounded managed renderer."),
            Entry(TilingPatternId, "resource", "Tiling patterns", PdfRenderSupportLevel.Supported, "Colored and bounded uncolored tiling patterns are projected for fill, stroke, and text painting through shared Drawing vector patterns."),
            Entry(UnsupportedTilingPatternId, "resource", "Unsupported tiling pattern", PdfRenderSupportLevel.Unsupported, "The tiling pattern is malformed or exceeds the managed renderer's bounded pattern contract."),
            Entry(XObjectId, "resource", "Unsupported XObject subtype", PdfRenderSupportLevel.Unsupported, "The XObject subtype is not projected by the managed renderer.")
        };
        Array.Sort(entries, static (left, right) => string.CompareOrdinal(left.Id, right.Id));
        return Array.AsReadOnly(entries);
    }

    private static PdfRenderCapability Entry(string id, string category, string feature, PdfRenderSupportLevel supportLevel, string message) =>
        new PdfRenderCapability(id, category, feature, supportLevel, message);
}
