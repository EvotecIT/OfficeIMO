using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal static partial class HtmlRenderSystemFontLoader {
    /// <summary>
    /// Registers an installed face for each Indic or Southeast Asian script that the visible text uses and no registered face covers.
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
                foreach ((string script, string text) in OfficeShapedScriptFonts.EnumerateRuns(node.Data)) {
                    cancellationToken.ThrowIfCancellationRequested();
                    bool covered = fonts.TryResolveFaceForText(text, families, out OfficeFontFace? face, descriptor);
                    // A face the document supplies in the requested style keeps its place.
                    if (covered && face!.Descriptor == descriptor) continue;
                    // Without a face yet, later text can still name a family that was not tried.
                    if (!selected.TryGetValue(script, out string? family) || family == null) {
                        if (covered) continue;
                        IEnumerable<string> candidates = OfficeShapedScriptFonts.InstalledFamiliesFor(script).Where(name => tried.Add((script, name)));
                        if (allowDocumentFamilies) {
                            // The document's own names share one limit, since each can search the installed fonts.
                            candidates = fonts.GetParsedFamilyNames(families).Where(name => tried.Add((script, name)))
                                .TakeWhile(_ => documentAttempts++ < MaximumFamilyAttempts).Concat(candidates);
                        }
                        family = candidates.FirstOrDefault(candidate => OfficeShapedScriptFonts.CanShape(candidate, text, options.TextShapingProvider,
                            options.TextShapingLanguage, RemainingFontBytes(resources), resources.MaxResourceBytes, cancellationToken));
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
}
