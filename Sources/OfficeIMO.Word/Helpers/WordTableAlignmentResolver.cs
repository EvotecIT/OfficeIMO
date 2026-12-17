using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Resolves table alignment, including logical start and end for the table's direction.</summary>
internal static class WordTableAlignmentResolver {
    internal static OfficeHorizontalAlignment? Read(OfficeXmlNode justification, bool rightToLeft) {
        string? token = justification.WVal();
        if (token == "start") return rightToLeft ? OfficeHorizontalAlignment.Right : OfficeHorizontalAlignment.Left;
        if (token == "end") return rightToLeft ? OfficeHorizontalAlignment.Left : OfficeHorizontalAlignment.Right;
        return token == null ? null : WordXmlEdits.Token(
            WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficeHorizontalAlignment value), value, token);
    }

    internal static bool IsRightToLeft(OfficeXmlNode properties) {
        OfficeXmlNode direction = properties.WChild("bidiVisual");
        if (direction.IsNone) return false;
        return direction.IsOn();
    }
}
