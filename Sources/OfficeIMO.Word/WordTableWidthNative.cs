using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    /// <summary>Reads preferred table measurements without assuming the stored value is an integer.</summary>
    internal static class WordTableWidthNative {
        // Read lexical type tokens without EnumValue.Value, which throws on unknown values.
        internal static string? NativeType(OfficeXmlNode width) {
            string token = width.WAttr("type") ?? "dxa";
            return token is "dxa" or "pct" or "auto" or "nil" ? token : null;
        }

        /// <summary>Reads authored preferences without changing lexical or partial native declarations.
        /// Missing measurements remain in XML and read as zero; layout uses its separate table/cell rules.
        /// Unsupported declarations throw only when requesting the public value, never on native preservation.</summary>
        internal static WordTableWidth? Read(OfficeXmlNode width) {
            if (width.IsNone) return null;
            string? type = NativeType(width);
            string value = width.WAttr("w")?.Trim() ?? string.Empty;
            if (type == null) throw new NotSupportedException("Unsupported Word preferred-width type: " + width.WAttr("type"));
            if (value.EndsWith("%", StringComparison.Ordinal)) {
                string numeric = value.Substring(0, value.Length - 1);
                if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(numeric, NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) &&
                    percent >= 0 && !double.IsNaN(percent) && !double.IsInfinity(percent) && percent <= int.MaxValue / 50d)
                    return WordTableWidth.Percent(percent);
                throw new NotSupportedException("Unsupported Word percentage width: " + value);
            }
            if (type == "auto") return WordTableWidth.Auto;
            if (type == "nil") return WordTableWidth.Nil;
            int number = 0;
            if (value.Length != 0 && (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out number) || number < 0))
                throw new NotSupportedException("Unsupported Word preferred width: " + value);
            return type == "pct" ? WordTableWidth.Percent(number / 50d)
                : WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)number * 635)));
        }

        /// <summary>Writes both native attributes before any dependent layout refresh.</summary>
        internal static void Write(OfficeXmlNode native, WordTableWidth width) {
            native.SetAttribute(W, "type", width.Kind == WordTableWidthKind.Length ? "dxa"
                : width.Kind == WordTableWidthKind.Percent ? "pct"
                : width.Kind == WordTableWidthKind.Auto ? "auto" : "nil");
            native.SetAttribute(W, "w", width.ToNativeValue().ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>Reads a numeric native measurement without resolving its unit or inventing a missing value.</summary>
        internal static int? NumericValue(OfficeXmlNode width) =>
            int.TryParse(width.WAttr("w"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : (int?)null;

        internal static string? ResolveType(OfficeXmlNode width) {
            string? rawWidth = width.WAttr("w");
            string value = rawWidth?.Trim() ?? string.Empty;
            bool percentage = value.EndsWith("%", StringComparison.Ordinal);
            string? type = NativeType(width);
            if (type == null) return null;
            if (value.Length == 0) return "auto";
            string numeric = percentage ? value.Substring(0, value.Length - 1) : value;
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(numeric, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) && number == 0D)
                return "auto";
            if (percentage) return "pct";
            return type == "nil" ? "auto" : type;
        }

        /// <summary>Cell measurements retain zero absolute preferences; an absent measurement is automatic.</summary>
        internal static string? ResolveCellType(OfficeXmlNode width) {
            if (width.IsNone) return "auto";
            if (NativeType(width) == null) return null;
            string value = width.WAttr("w")?.Trim() ?? string.Empty;
            if (value.Length == 0) return "dxa";
            if (value.EndsWith("%", StringComparison.Ordinal)) return "pct";
            return NativeType(width);
        }

        internal static double? AbsoluteCellPoints(WordTableCell cell) => AbsoluteCellPoints(cell.PropertiesNode().WChild("tcW"));

        internal static double? AbsoluteCellPoints(OfficeXmlNode width) {
            if (ResolveCellType(width) != "dxa") return null;
            string? value = width.WAttr("w");
            if (string.IsNullOrWhiteSpace(value)) return 0D;
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips) && twips >= 0
                ? twips / 20D : null;
        }

        internal static bool PreservesCellGrid(WordTableCell cell) =>
            ResolveCellType(cell.PropertiesNode().WChild("tcW")) == "nil";

        internal static bool HasAbsoluteCellPreference(WordTableCell cell) =>
            AbsoluteCellPoints(cell).HasValue || PreservesCellGrid(cell);

        internal static bool CanDisableCellWrapping(WordTableCell cell) {
            string? type = ResolveCellType(cell.PropertiesNode().WChild("tcW"));
            return type == "auto" || type == "pct";
        }

        internal static double? Percentage(string? rawWidth) {
            if (string.IsNullOrWhiteSpace(rawWidth)) return null;
            string value = rawWidth!.Trim();
            bool percentage = value.EndsWith("%", StringComparison.Ordinal);
            string numeric = percentage ? value.Substring(0, value.Length - 1) : value;
            if (!percentage) {
                return int.TryParse(numeric, NumberStyles.Integer, CultureInfo.InvariantCulture, out int integer) && integer > 0
                    ? integer / 5000D : null;
            }
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(numeric, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ||
                number <= 0D || double.IsNaN(number) || double.IsInfinity(number)) return null;
            return number / 100D;
        }
    }
}
