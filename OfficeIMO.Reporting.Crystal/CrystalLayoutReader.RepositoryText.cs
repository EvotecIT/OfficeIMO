using System.Xml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private static bool IsRepositoryTextReference(string value) {
        const string prefix = "osca:iiop://";
        const string schema = ";SCHEMA=\"mor://Crystal Repository/";
        const string suffix = ";VERSION=1\"";
        int schemaStart = value.IndexOf(schema, StringComparison.Ordinal);
        int identifierStart = schemaStart + schema.Length;
        return value.StartsWith(prefix, StringComparison.Ordinal) && schemaStart > prefix.Length
            && value.Length == identifierStart + 38 + suffix.Length && value.EndsWith(suffix, StringComparison.Ordinal)
            && Guid.TryParseExact(value.Substring(identifierStart, 38), "B", out _);
    }

    private string ReadRepositoryLiteral(CrystalRecordReader text) {
        string literal = text.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, allowFormulaWhitespace: true);
        Require(!string.IsNullOrWhiteSpace(literal) && literal.IndexOfAny(['\r', '\n', '\t']) < 0, "Repository text snapshot literal");
        try {
            XmlConvert.VerifyXmlChars(literal);
        } catch (XmlException ex) {
            throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", "Layout", "The repository snapshot contains invalid text characters.", ex);
        }
        return literal;
    }

    private (string Target, string? Hint) ReadRepositoryHyperlink(string target, CrystalRecordReader format) {
        bool normalized = OfficeDrawingLinkPolicy.TryNormalize(target, out string safeTarget);
        bool email = safeTarget.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase);
        Require(normalized && Uri.TryCreate(safeTarget, UriKind.Absolute, out var address) && address.IsWellFormedOriginalString()
            && (address.Scheme is "http" or "https" || (email && IsRepositoryMailbox(safeTarget.Substring(7)))),
            "Static repository text hyperlink");
        Require(format.ReadInt32() == 1, "Static repository text hyperlink options");
        string hint = ReadString(format);
        Require(format.ReadUInt16() == (email ? 1 : 0) && format.Matches(new byte[6]),
            "Static repository text hyperlink options");
        return (safeTarget, string.IsNullOrWhiteSpace(hint) ? null : hint);
    }

    private static bool IsRepositoryMailbox(string value) {
        int separator = value.IndexOf('@');
        return separator > 0 && separator < value.Length - 1 && separator == value.LastIndexOf('@')
            && value.All(character => character is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9'
                or '.' or '-' or '_' or '+' or '@');
    }
}
