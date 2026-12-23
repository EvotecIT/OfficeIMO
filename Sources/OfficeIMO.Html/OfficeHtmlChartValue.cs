using System.Globalization;
using System.Text;
using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>Chart data table values shared by semantic Office HTML adapters.</summary>
internal static class OfficeHtmlChartValue {
    private const string Attribute = "data-officeimo-value";

    /// <summary>
    /// Ends the opening cell tag and writes the value. A culture changes only the visible text; the invariant value then
    /// goes in an attribute, so importers read the same number.
    /// </summary>
    internal static void AppendContent(StringBuilder html, double value, CultureInfo? culture) {
        string invariant = OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture);
        if (culture != null) html.Append(' ').Append(Attribute).Append("=\"").Append(invariant).Append('"');
        html.Append('>').Append(culture == null ? invariant
            : OfficeHtmlText.Escape(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, culture)));
    }

    /// <summary>The invariant value of a localized cell, or null when its text is already invariant.</summary>
    internal static string? Read(IElement cell) => cell.GetAttribute(Attribute);
}
