using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>A print setting a printer can honor or ignore.</summary>
public enum PrintSettingKind {
    /// <summary><see cref="PrintDeliveryOptions.Copies"/>.</summary>
    Copies,
    /// <summary><see cref="PrintDeliveryOptions.Duplex"/>.</summary>
    Duplex,
    /// <summary>The sheets' paper size.</summary>
    Paper,
    /// <summary><see cref="PrintDeliveryOptions.PaperSourceId"/>.</summary>
    PaperSource,
    /// <summary><see cref="PrintDeliveryOptions.MediaTypeId"/>.</summary>
    MediaType,
    /// <summary><see cref="PrintDeliveryOptions.Borderless"/>.</summary>
    Borderless,
    /// <summary>One entry of <see cref="PrintDeliveryOptions.Finishings"/>.</summary>
    Finishing,
    /// <summary><see cref="PrintDeliveryOptions.Quality"/>.</summary>
    Quality,
    /// <summary><see cref="PrintLayoutOptions.ColorMode"/>.</summary>
    Color,
    /// <summary>Another attribute the printer reported; <see cref="PrintSetting.Attribute"/> names it.</summary>
    Other
}

/// <summary>A requested print setting and what the printer does with it.</summary>
/// <param name="Kind">Which setting.</param>
/// <param name="Requested">The requested value.</param>
/// <param name="Effective">The value the printer is expected to use, or null when it is not known.</param>
/// <param name="IsIgnored">True when the printer does not support the requested value, so the job prints without it.</param>
public sealed record PrintSetting(PrintSettingKind Kind, string Requested, string? Effective = null, bool IsIgnored = false) {
    /// <summary>The IPP attribute the printer named, such as <c>media-col</c>, or null when the setting was checked before sending.</summary>
    public string? Attribute { get; init; }
}

/// <summary>Collects the requested settings a printer cannot honor, the same way for every transport.</summary>
internal sealed class IgnoredPrintSettings {
    private readonly List<PrintSetting> _items = new();
    private readonly PrintDeliveryOptions _options;
    private readonly PrintPlan _plan;

    internal IgnoredPrintSettings(PrintDeliveryOptions options, PrintPlan plan) {
        _options = options;
        _plan = plan;
    }

    internal int Count => _items.Count;
    internal bool Contains(PrintSettingKind kind) => _items.Any(item => item.Kind == kind);
    internal IReadOnlyList<PrintSetting> ToList() => _items.ToArray();

    internal void Add(PrintSettingKind kind, string? requested = null, string? effective = null, string? attribute = null) {
        string value = requested ?? Describe(kind, _options, _plan);
        int known = _items.FindIndex(item => item.Kind == kind && item.Requested == value && (kind != PrintSettingKind.Other || item.Attribute == attribute));
        if (known < 0) _items.Add(new PrintSetting(kind, value, effective, true) { Attribute = attribute });
        // The printer's own answer replaces what was expected from its capabilities.
        else if (attribute is not null) _items[known] = _items[known] with { Effective = effective, Attribute = _items[known].Attribute ?? attribute };
    }

    internal void Add(PrintFinishing finishing, string? attribute = null) => Add(PrintSettingKind.Finishing, finishing.ToString(), attribute: attribute);

    /// <summary>Adds the attributes an IPP printer reported as unsupported or substituted.</summary>
    internal void AddAttributes(IEnumerable<string> attributes) {
        foreach (string attribute in attributes) {
            switch (attribute) {
                case "copies": Add(PrintSettingKind.Copies, attribute: attribute); break;
                case "sides": Add(PrintSettingKind.Duplex, attribute: attribute); break;
                case "media" or "media-size" or "media-size-name": Add(PrintSettingKind.Paper, attribute: attribute); break;
                case "media-source" when _options.PaperSourceId is not null: Add(PrintSettingKind.PaperSource, attribute: attribute); break;
                case "media-type" when _options.MediaTypeId is not null: Add(PrintSettingKind.MediaType, attribute: attribute); break;
                case "media-col": AddMediaCollection(attribute); break;
                case "finishings" or "finishings-col" when _options.Finishings.Count > 0:
                    foreach (PrintFinishing finishing in _options.Finishings) Add(finishing, attribute);
                    break;
                case "print-quality": Add(PrintSettingKind.Quality, attribute: attribute); break;
                case "print-color-mode": Add(PrintSettingKind.Color, attribute: attribute); break;
                default: Add(PrintSettingKind.Other, attribute, attribute: attribute); break;
            }
        }
    }

    /// <summary>A media collection carries the paper size with whichever media options were requested, and a printer ignores it as a whole.</summary>
    private void AddMediaCollection(string attribute) {
        if (_options.PaperSourceId is not null) Add(PrintSettingKind.PaperSource, attribute: attribute);
        if (_options.MediaTypeId is not null) Add(PrintSettingKind.MediaType, attribute: attribute);
        if (_options.Borderless) Add(PrintSettingKind.Borderless, attribute: attribute);
        Add(PrintSettingKind.Paper, attribute: attribute);
    }

    /// <summary>Refuses the job when exact settings are required and something would be ignored.</summary>
    internal void ThrowIfExactRequired() {
        if (_options.RequireExactSettings && _items.Count > 0) throw PrinterException.Unsupported(ToList());
    }

    internal static string Describe(PrintSettingKind kind, PrintDeliveryOptions options, PrintPlan plan) => kind switch {
        PrintSettingKind.Copies => options.Copies.ToString(CultureInfo.InvariantCulture),
        PrintSettingKind.Duplex => options.Duplex.ToString(),
        PrintSettingKind.Paper => string.Join(", ", plan.Sheets.Select(sheet => Describe(sheet.PaperSize)).Distinct()),
        PrintSettingKind.PaperSource => options.PaperSourceId ?? string.Empty,
        PrintSettingKind.MediaType => options.MediaTypeId ?? string.Empty,
        PrintSettingKind.Borderless => options.Borderless ? "true" : "false",
        PrintSettingKind.Quality => options.Quality.ToString(),
        PrintSettingKind.Color => plan.ColorMode.ToString(),
        _ => string.Empty
    };

    /// <summary>Names a paper by its portrait size, because turning the sheet does not ask for another paper.</summary>
    internal static string Describe(OfficePageSize paper) => string.Format(CultureInfo.InvariantCulture, "{0:0.#} x {1:0.#} mm",
        Round(paper.Portrait().Width.ToMillimeters()), Round(paper.Portrait().Height.ToMillimeters()));

    // Sizes given in whole points, such as 842 x 1190 for A3, are a fraction of a millimetre off their name.
    private static double Round(double millimeters) => Math.Abs(millimeters - Math.Round(millimeters)) < 0.2 ? Math.Round(millimeters) : millimeters;
}
