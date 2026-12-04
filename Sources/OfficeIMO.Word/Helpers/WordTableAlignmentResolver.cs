using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Resolves table alignment, including logical start and end for the table's direction.</summary>
internal static class WordTableAlignmentResolver {
    internal static WordTableAlignment? Read(OfficeXmlNode justification, bool rightToLeft) {
        string? token = justification.WVal();
        if (token == "start") return rightToLeft ? WordTableAlignment.Right : WordTableAlignment.Left;
        if (token == "end") return rightToLeft ? WordTableAlignment.Left : WordTableAlignment.Right;
        return token == null ? null : WordXmlEdits.Token(
            WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTableAlignment value), value, token);
    }

    internal static bool IsRightToLeft(OfficeXmlNode properties) {
        OfficeXmlNode direction = properties.WChild("bidiVisual");
        if (direction.IsNone) return false;
        return direction.IsOn();
    }
}
