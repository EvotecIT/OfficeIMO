using System.Text.Json;
using OfficeIMO.Web.Converter.Models;
using OfficeIMO.Web.Converter.Services;

namespace OfficeIMO.Web.Converter.Engine;

internal static partial class PdfTool {
    /// <summary>Slot of the watermark or signature picture; the PDF is in slot 0.</summary>
    private const int PictureSlot = 1;

    private static PdfToolSettings? ReadSettings(ToolSession session, PdfToolKind kind, ToolOptions options) => kind switch {
        PdfToolKind.ImagesToPdf => new PdfImagePageSettings(options.Text("paper", "a4"), options.Text("margin", "none")),
        PdfToolKind.PageNumbers => NeedFonts(new PdfPageNumberSettings(
            options.Text("position", "bottom-center"),
            PagePattern(options),
            options.Number("start", 1),
            options.Flag("skipFirst"),
            options.Number("size", 10)), static settings => settings.Pattern),
        PdfToolKind.Watermark => NeedFonts(new PdfWatermarkSettings(
            options.Text("text").Trim(),
            options.Text("kind", "text") == "picture" ? session.Input(PictureSlot).Bytes : null,
            options.Text("direction", "diagonal"),
            options.Text("size", "medium"),
            options.Text("color", "gray"),
            options.Number("opacity", 25),
            options.Text("layer") == "behind",
            string.IsNullOrWhiteSpace(options.Text("pages")) ? "all" : options.Text("pages")), static settings => settings.Text),
        PdfToolKind.Sign => new PdfSignatureSettings(
            session.Input(PictureSlot).Bytes,
            Parse(options.Text("placements", "[]"), EngineJsonContext.Default.PdfPagePlacementArray)),
        PdfToolKind.FillForm => NeedFonts(new PdfFormFillSettings(
            Parse(options.Text("values", "{}"), EngineJsonContext.Default.DictionaryStringStringArray),
            options.Flag("flatten")), settings => string.Concat(settings.Values.Values.SelectMany(static value => value)
                // Locking the answers can redraw those already in the form too.
                .Concat(settings.Flatten ? BrowserPdfToolService.ReadForm(session.Input()).Fields.SelectMany(static field => field.Values) : []))),
        _ => null
    };

    private static ToolResultDocument ReadForm(ToolSession session) {
        PdfFormView form = BrowserPdfToolService.ReadForm(session.Input());
        ToolVerdict verdict = form.Fields.Any(static field => !field.ReadOnly && field.Kind is not ("signature" or "button"))
            ? new(ToolTone.Good, "Form ready", ToolFormat.Count(form.Fields.Count, "field"))
            : new(ToolTone.Info, "This PDF has no fields to fill in", form.HasXfa
                ? "Its form uses an older Adobe format (XFA) that only Adobe software can show."
                : "The lines and boxes on its pages are only drawn there.");
        return new ToolResultDocument(true, verdict, [], [], [], null, 0, Form: form);
    }

    private static string PagePattern(ToolOptions options) {
        string custom = options.Text("wording").Trim();
        if (custom.Length > 0) return custom;
        return options.Text("format", "number") switch {
            "page" => "Page {n}",
            "number-of" => "{n} of {total}",
            "page-of" => "Page {n} of {total}",
            _ => "{n}"
        };
    }

    /// <summary>Asks the worker for the Japanese, Arabic and symbol fonts when the visitor's own words need them.</summary>
    private static T NeedFonts<T>(T settings, Func<T, string> text) where T : PdfToolSettings {
        if (BrowserFallbackFonts.Needed(text(settings)) && !BrowserFallbackFonts.IsAvailable) {
            throw new EngineNeedsAssemblyException(BrowserFallbackFonts.AssetName);
        }
        return settings;
    }

    private static T Parse<T>(string json, System.Text.Json.Serialization.Metadata.JsonTypeInfo<T> type) where T : class =>
        JsonSerializer.Deserialize(json, type) ?? throw new ArgumentException("A setting from the page is empty.");
}
