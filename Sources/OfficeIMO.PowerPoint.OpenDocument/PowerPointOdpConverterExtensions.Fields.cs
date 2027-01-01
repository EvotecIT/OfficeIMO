using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static readonly XName OdpDateField = OdfNamespaces.Text + "date";
    private static readonly XName OdpTimeField = OdfNamespaces.Text + "time";

    // What each date and time field of PowerPoint shows: w weekday, d and D day, m to MMMM month, y and Y year, and the clock.
    // Lower case letters stand for the short form, and the order is the one that English text has.
    private static readonly Dictionary<string, string> DateFieldPatterns = new(StringComparer.Ordinal) {
        ["datetime"] = "m/d/Y", ["datetime1"] = "m/d/Y", ["datetime2"] = "W, B d, Y", ["datetime3"] = "d B Y", ["datetime4"] = "B d, Y",
        ["datetime5"] = "D-b-y", ["datetime6"] = "B y", ["datetime7"] = "b-y", ["datetime8"] = "m/d/Y h:N p", ["datetime9"] = "m/d/Y h:N:S p",
        ["datetime10"] = "H:N", ["datetime11"] = "H:N:S", ["datetime12"] = "h:N p", ["datetime13"] = "h:N:S p"
    };

    /// <summary>Writes a slide number or date that ODP keeps up to date, with the text that the slide shows now.</summary>
    private static bool TryAddOdpField(PowerPointParagraphInline field, XElement words, PowerPointToOdpTextConversionState state, string? language) {
        XElement? result = null;
        if (field.FieldType == "slidenum") {
            // ODP always counts from one.
            if (state.FirstSlideNumber == 1) result = new XElement(OdpPageNumberField);
        } else if (field.FieldType is { } type && DateFieldPatterns.TryGetValue(type, out string? pattern)) {
            bool time = pattern.IndexOf('Y') < 0 && pattern.IndexOf('y') < 0;
            result = new XElement(time ? OdpTimeField : OdpDateField,
                new XAttribute(OdfNamespaces.Style + "data-style-name", GetOdpDateStyle(pattern, time, language, words, state)));
        }
        if (result == null) return false;
        OdfTextCodec.Append(result, field.Text);
        words.RemoveNodes();
        words.Add(result);
        return true;
    }

    private static string GetOdpDateStyle(string pattern, bool time, string? language, XElement words, PowerPointToOdpTextConversionState state) {
        string part = state.Document.GetPartPath(words);
        if (state.DateStyles.TryGetValue((part, pattern, language), out string? name)) return name;
        name = "ofFieldDate" + (state.DateStyles.Count + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        var style = new XElement(OdfNamespaces.Number + (time ? "time-style" : "date-style"), new XAttribute(OdfNamespaces.Style + "name", name));
        string[] culture = (language ?? string.Empty).Split('-');
        if (culture[0].Length is 2 or 3) {
            style.Add(new XAttribute(OdfNamespaces.Number + "language", culture[0]));
            if (culture.Length > 1 && culture[1].Length == 4) style.Add(new XAttribute(OdfNamespaces.Number + "script", culture[1]));
            if (culture[culture.Length - 1].Length == 2 && culture.Length > 1) style.Add(new XAttribute(OdfNamespaces.Number + "country", culture[culture.Length - 1]));
        }
        // The order of day, month and year follows the language.
        if (!time) style.Add(new XAttribute(OdfNamespaces.Number + "automatic-order", "true"));
        foreach (char symbol in pattern) {
            (string? element, bool isLong, bool textual) = symbol switch {
                'W' => ("day-of-week", true, false), 'd' => ("day", false, false), 'D' => ("day", true, false), 'm' => ("month", false, false),
                'b' => ("month", false, true), 'B' => ("month", true, true), 'y' => ("year", false, false), 'Y' => ("year", true, false),
                'H' => ("hours", true, false), 'h' => ("hours", false, false), 'N' => ("minutes", true, false), 'S' => ("seconds", true, false),
                'p' => ("am-pm", false, false), _ => ((string?)null, false, false)
            };
            if (element == null) {
                if (style.LastNode is XElement text && text.Name == OdfNamespaces.Number + "text") text.Value += symbol;
                else style.Add(new XElement(OdfNamespaces.Number + "text", symbol.ToString()));
                continue;
            }
            var component = new XElement(OdfNamespaces.Number + element);
            if (isLong) component.Add(new XAttribute(OdfNamespaces.Number + "style", "long"));
            if (textual) component.Add(new XAttribute(OdfNamespaces.Number + "textual", "true"));
            style.Add(component);
        }
        XElement root = state.Document.GetXml(part).Root!;
        OdfXmlContainers.Ensure(root, OdfNamespaces.Office + "automatic-styles").Add(style);
        state.Document.MarkPartDirty(part);
        return state.DateStyles[(part, pattern, language)] = name;
    }

    /// <summary>The PowerPoint field that shows the same as a date or time in ODP, or null for one that stays as it is.</summary>
    private static string? ReadOdpDateField(OdpDocument source, XElement field) {
        if (field.Name != OdpDateField && field.Name != OdpTimeField ||
            OdfBoolean.ReadCompatible((string?)field.Attribute(OdfNamespaces.Text + "fixed"), false) ||
            (string?)field.Attribute(OdfNamespaces.Text + (field.Name == OdpDateField ? "date-adjust" : "time-adjust")) is { Length: > 0 }) return null;
        return ReadOdpDateFieldType(source, (string?)field.Attribute(OdfNamespaces.Style + "data-style-name"), field);
    }

    private static string ReadOdpDateFieldType(OdpDocument source, string? styleName, XElement field) {
        XElement? style = null;
        try { style = styleName == null ? null : source.Styles.FindDataStyle(styleName, source.GetPartPath(field))?.Element; }
        catch (InvalidDataException) { }
        if (style == null) return field.Name == OdpTimeField ? "datetime10" : "datetime1";
        bool Has(string name) => style.Element(OdfNamespaces.Number + name) != null;
        bool Is(string name, string attribute, string value) => (string?)style.Element(OdfNamespaces.Number + name)?.Attribute(OdfNamespaces.Number + attribute) == value;
        bool seconds = Has("seconds"), textual = Is("month", "textual", "true"), isLong = Is("month", "style", "long");
        if (!Has("day") && !Has("month") && !Has("year")) return Has("am-pm") ? seconds ? "datetime13" : "datetime12" : seconds ? "datetime11" : "datetime10";
        if (Has("hours")) return seconds ? "datetime9" : "datetime8";
        if (Has("day-of-week")) return "datetime2";
        if (!textual) return "datetime1";
        if (!Has("day")) return isLong ? "datetime6" : "datetime7";
        if (!isLong) return "datetime5";
        return style.Elements().First(static part => part.Name.LocalName is "day" or "month").Name.LocalName == "month" ? "datetime4" : "datetime3";
    }

    /// <summary>The language that a date style states, or null when it follows the text.</summary>
    private static string? ReadOdpDateLanguage(OdpDocument source, string? styleName, XElement field) {
        XElement? style = null;
        try { style = styleName == null ? null : source.Styles.FindDataStyle(styleName, source.GetPartPath(field))?.Element; }
        catch (InvalidDataException) { }
        string? language = (string?)style?.Attribute(OdfNamespaces.Number + "language"), script = (string?)style?.Attribute(OdfNamespaces.Number + "script"), country = (string?)style?.Attribute(OdfNamespaces.Number + "country");
        return string.IsNullOrEmpty(language) ? null : string.Join("-", new[] { language, script, country }.Where(static part => !string.IsNullOrEmpty(part)));
    }

    /// <summary>Whether the PowerPoint field shows the date in the same form as the ODP one, apart from what follows the language.</summary>
    private static bool IsSameDateForm(OdpDocument source, XElement field, string type) {
        XElement? style = null;
        try { style = (string?)field.Attribute(OdfNamespaces.Style + "data-style-name") is { } name ? source.Styles.FindDataStyle(name, source.GetPartPath(field))?.Element : null; }
        catch (InvalidDataException) { }
        if (style == null) return true;
        // The words between the parts follow the language, but no language puts other signs there.
        if (style.Elements(OdfNamespaces.Number + "text").Any(static text => text.Value.Any(static sign => !char.IsLetter(sign) && !char.IsWhiteSpace(sign) && ".,-/:\u2019'".IndexOf(sign) < 0))) return false;
        IEnumerable<string> shown = style.Elements().Select(static part => part.Name.LocalName).Where(static name => name is not ("text" or "am-pm"));
        IEnumerable<string> written = DateFieldPatterns[type].Select(static symbol => symbol switch {
            'W' => "day-of-week", 'd' or 'D' => "day", 'm' or 'b' or 'B' => "month", 'y' or 'Y' => "year",
            'H' or 'h' => "hours", 'N' => "minutes", 'S' => "seconds", _ => string.Empty
        }).Where(static name => name.Length > 0);
        if (!shown.OrderBy(static name => name, StringComparer.Ordinal).SequenceEqual(written.OrderBy(static name => name, StringComparer.Ordinal))) return false;
        string pattern = DateFieldPatterns[type];
        XElement? year = style.Element(OdfNamespaces.Number + "year"), month = style.Element(OdfNamespaces.Number + "month");
        if (year == null) return true;
        if (IsLong(year) != pattern.Contains('Y') || month != null && pattern.IndexOfAny(new[] { 'b', 'B' }) >= 0 && IsLong(month) != pattern.Contains('B')) return false;
        if (!pattern.StartsWith("m/d", StringComparison.Ordinal) || OdfBoolean.ReadCompatible((string?)style.Attribute(OdfNamespaces.Number + "automatic-order"), false)) return true;
        // PowerPoint writes a date in numbers as its language does.
        DateTimeFormatInfo usual = OdfTextCultureResolver.Resolve(ReadOdpDateLanguage(source, (string?)field.Attribute(OdfNamespaces.Style + "data-style-name"), field) ?? source.Properties.Language).DateTimeFormat;
        XElement[] parts = style.Elements().SkipWhile(static part => part.Name.LocalName == "text").TakeWhile(static part => part.Name.LocalName is "day" or "month" or "year" or "text").ToArray();
        string order = string.Concat(parts.Where(static part => part.Name.LocalName != "text").Select(static part => part.Name.LocalName == "month" ? 'M' : part.Name.LocalName[0]));
        string[] separators = parts.Take(Array.FindLastIndex(parts, static part => part.Name.LocalName != "text") + 1).Where(static part => part.Name.LocalName == "text").Select(static part => part.Value.Trim()).ToArray();
        return order == string.Concat(usual.ShortDatePattern.Where(static symbol => symbol is 'd' or 'M' or 'y').Distinct()) && separators.Length == 2 && separators.All(separator => separator == usual.DateSeparator.Trim());

        static bool IsLong(XElement part) => (string?)part.Attribute(OdfNamespaces.Number + "style") == "long";
    }
}
