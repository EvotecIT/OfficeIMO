using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal static partial class HtmlRenderSystemFontLoader {
    /// <summary>
    /// Registers an installed face for each Indic script that the visible text uses and no registered face covers.
    /// The general Unicode fonts of the later fallbacks have glyphs for these scripts, but not always the layout
    /// tables that form their syllables, so only a face the shaping provider accepts is registered.
    /// </summary>
    private static void LoadShapedScriptFaces(IEnumerable<(IElement Element, string Families, OfficeFontFaceDescriptor Descriptor)> requests,
        OfficeFontFaceCollection fonts, HtmlRenderOptions options, HtmlResourceSession resources, HtmlDiagnosticReport diagnostics,
        bool allowDocumentFamilies, HtmlDisclosureState disclosures, CancellationToken cancellationToken) {
        var selected = new Dictionary<string, string?>(StringComparer.Ordinal);
        var styled = new HashSet<(string Family, OfficeFontFaceDescriptor Descriptor)>();
        var tried = new HashSet<(string Script, string Family)>();
        int documentAttempts = 0;
        foreach ((IElement element, string families, OfficeFontFaceDescriptor descriptor) in requests) {
            foreach (IText node in element.ChildNodes.OfType<IText>()) {
                if (disclosures.IsClosedChild(node)) continue;
                foreach ((string script, string text) in EnumerateIndicRuns(node.Data)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    bool covered = fonts.TryResolveFaceForText(text, families, out OfficeFontFace? face, descriptor);
                    // A face the document supplies in the requested style keeps its place.
                    if (covered && face!.Descriptor == descriptor) continue;
                    // Without a face yet, later text can still name a family that was not tried.
                    if (!selected.TryGetValue(script, out string? family) || family == null) {
                        if (covered) continue;
                        IEnumerable<string> candidates = InstalledFamiliesFor(script).Where(name => tried.Add((script, name)));
                        if (allowDocumentFamilies) {
                            // The document's own names share one limit, since each can search the installed fonts.
                            candidates = fonts.GetParsedFamilyNames(families).Where(name => tried.Add((script, name)))
                                .TakeWhile(_ => documentAttempts++ < MaximumFamilyAttempts).Concat(candidates);
                        }
                        family = candidates.FirstOrDefault(candidate => CanShape(candidate, text, options, resources, cancellationToken));
                        selected[script] = family;
                        if (family != null && Register(family, OfficeFontFaceDescriptor.Regular)) fonts.AddFallbackFamily(family);
                    }
                    if (family != null && descriptor != OfficeFontFaceDescriptor.Regular) Register(family, descriptor);
                }
            }
        }

        bool Register(string family, OfficeFontFaceDescriptor descriptor) {
            if (!styled.Add((family, descriptor))) return false;
            if (!fonts.TryAddInstalledFamily(family, descriptor, RemainingFontBytes(resources), cancellationToken,
                    out int bytes, out _, resources.MaxResourceBytes)) return false;
            resources.AcceptDecodedFontBytes(bytes);
            diagnostics.Add("OfficeIMO.Html.Renderer", "InstalledFontResolved",
                "An installed face was loaded for a script that no other font covers.", OfficeDiagnosticSeverity.Information,
                family, "weight=" + descriptor.Weight + ";decodedBytes=" + bytes);
            return true;
        }
    }

    private static int RemainingFontBytes(HtmlResourceSession resources) =>
        (int)Math.Max(0L, Math.Min(resources.RemainingFontBytes, int.MaxValue));

    private static bool CanShape(string family, string text, HtmlRenderOptions options, HtmlResourceSession resources,
        CancellationToken cancellationToken) {
        // A trial collection keeps a rejected face out of the document's fonts.
        var trial = new OfficeFontFaceCollection();
        if (!trial.TryAddInstalledFamily(family, OfficeFontFaceDescriptor.Regular, RemainingFontBytes(resources), cancellationToken,
                out _, out _, resources.MaxResourceBytes)
            || !trial.TryResolveFaceForText(text, family, out OfficeFontFace? face)
            || face?.Program is not IOfficeFontProgram program) return false;
        IOfficeTextShapingProvider provider = options.TextShapingProvider ?? OfficeManagedTextShapingProvider.Instance;
        return provider.ShapeText(new OfficeTextShapingRequest(text, program.DisplayName ?? family,
            program is OfficeTrueTypeFont trueType ? trueType.FontDataForShaping : program.GetFontDataForShaping(), program.IsOpenTypeCff,
            program.UnitsPerEm, OfficeTextDirection.LeftToRight, options.TextShapingLanguage, program.CollectionIndex,
            (program as IOfficeVariableFontProgram)?.VariationCoordinatesForShaping, cancellationToken: cancellationToken)) != null;
    }

    private static IEnumerable<(string Script, string Text)> EnumerateIndicRuns(string text) {
        int start = 0;
        string? script = null;
        for (int index = 0; index <= text.Length; index++) {
            // All of these scripts are in the Basic Multilingual Plane.
            string? next = index < text.Length ? OfficeIndicProfiles.ScriptTag(text[index]) : null;
            if (next == script || script != null && index < text.Length && text[index] is '\u200C' or '\u200D') continue;
            if (script != null) yield return (script, text.Substring(start, index - start));
            script = next;
            start = index;
        }
    }

    // Windows, macOS and common Linux families, in that order. A family that is not installed costs one lookup.
    private static string[] InstalledFamiliesFor(string script) => script switch {
        "dev2" => new[] { "Nirmala UI", "Devanagari Sangam MN", "Noto Sans Devanagari", "Lohit Devanagari" },
        "bng2" => new[] { "Nirmala UI", "Bangla Sangam MN", "Noto Sans Bengali", "Lohit Bengali" },
        "gur2" => new[] { "Nirmala UI", "Gurmukhi Sangam MN", "Noto Sans Gurmukhi", "Lohit Gurmukhi" },
        "gjr2" => new[] { "Nirmala UI", "Gujarati Sangam MN", "Noto Sans Gujarati", "Lohit Gujarati" },
        "ory2" => new[] { "Nirmala UI", "Oriya Sangam MN", "Noto Sans Oriya", "Lohit Odia" },
        "tml2" => new[] { "Nirmala UI", "Tamil Sangam MN", "Tamil MN", "Noto Sans Tamil", "Lohit Tamil" },
        "tel2" => new[] { "Nirmala UI", "Telugu Sangam MN", "Noto Sans Telugu", "Lohit Telugu" },
        "knd2" => new[] { "Nirmala UI", "Kannada Sangam MN", "Noto Sans Kannada", "Lohit Kannada" },
        "mlm2" => new[] { "Nirmala UI", "Malayalam Sangam MN", "Noto Sans Malayalam", "Lohit Malayalam" },
        _ => Array.Empty<string>()
    };
}
