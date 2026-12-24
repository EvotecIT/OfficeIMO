using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using System.Xml;
using OfficeIMO.Html;

namespace OfficeIMO.Epub;

internal static class EpubXhtmlNamedEntities {
    private static readonly Regex NamedEntities = new(
        """
        <!--.*?(?:-->|\z)|<!\[CDATA\[.*?(?:\]\]>|\z)|<\?.*?(?:\?>|\z)
        |<!DOCTYPE\s+[^\s<>\[]+(?:\s+(?:(?<systemOnly>SYSTEM)|PUBLIC\s+(?<public>"[^"]*"|'[^']*'))\s+(?<system>"[^"]*"|'[^']*'))?\s*(?<subset>\[|>)
        |&(?<name>[A-Za-z][A-Za-z0-9]{1,7});
        """,
        RegexOptions.Singleline | RegexOptions.CultureInvariant | RegexOptions.IgnorePatternWhitespace);

    /// <summary>Maps standard XHTML 1.x entity references to numeric XML references without loading a DTD.</summary>
    internal static string Normalize(string source, CancellationToken token) {
        bool allowStandardEntities = true;
        return NamedEntities.Replace(source, match => {
            token.ThrowIfCancellationRequested();
            if (match.Groups["subset"].Success) {
                allowStandardEntities &= match.Groups["subset"].Value == ">" && !match.Groups["systemOnly"].Success &&
                    (!match.Groups["system"].Success || IsStandardDtd(match));
                return match.Value;
            }
            if (!allowStandardEntities || !match.Groups["name"].Success ||
                match.Value is "&amp;" or "&lt;" or "&gt;" or "&quot;" or "&apos;")
                return match.Value;
            string decoded = WebUtility.HtmlDecode(match.Value);
            return decoded.Length == 1
                ? "&#" + ((int)decoded[0]).ToString(CultureInfo.InvariantCulture) + ";"
                : match.Value;
        });
    }

    /// <summary>
    /// Parses a chapter for an export. The chapter keeps the markup the publication stores, so it accepts the same undeclared
    /// XHTML entities as the reader does.
    /// </summary>
    internal static HtmlConversionDocument ParseChapter(string source, HtmlLoadOptions options, CancellationToken token) {
        try {
            return HtmlConversionDocument.ParseXhtml(source, options, token);
        } catch (XmlException) {
            string normalized = Normalize(source, token);
            if (string.Equals(normalized, source, StringComparison.Ordinal)) throw;
            return HtmlConversionDocument.ParseXhtml(normalized, options, token);
        }
    }

    private static bool IsStandardDtd(Match declaration) {
        string? path = declaration.Groups["public"].Value.Trim('\'', '"') switch {
            "-//W3C//DTD XHTML 1.0 Strict//EN" => "xhtml1/DTD/xhtml1-strict.dtd",
            "-//W3C//DTD XHTML 1.0 Transitional//EN" => "xhtml1/DTD/xhtml1-transitional.dtd",
            "-//W3C//DTD XHTML 1.0 Frameset//EN" => "xhtml1/DTD/xhtml1-frameset.dtd",
            "-//W3C//DTD XHTML 1.1//EN" => "xhtml11/DTD/xhtml11.dtd",
            _ => null
        };
        string system = declaration.Groups["system"].Value.Trim('\'', '"');
        return path != null && (system == "http://www.w3.org/TR/" + path || system == "https://www.w3.org/TR/" + path);
    }
}
