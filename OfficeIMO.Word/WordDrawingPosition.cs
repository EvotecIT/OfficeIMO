using OfficeIMO.Word.OpenXml;


namespace OfficeIMO.Word;

/// <summary>Reads and writes DrawingML anchor reference tokens.</summary>
internal static class WordDrawingPosition {
    internal static T Parse<T>(string token) where T : struct, Enum {
        bool valid = Enum.TryParse(token, ignoreCase: true, out T value) && Enum.IsDefined(typeof(T), value) &&
            string.Equals(Token(value), token, StringComparison.Ordinal);
        return WordXmlEdits.Token(valid, value, token);
    }

    internal static string Token<T>(T value) where T : struct, Enum {
        if (Enum.GetName(typeof(T), value) is not { } name) throw new ArgumentOutOfRangeException(nameof(value));
        return char.ToLowerInvariant(name[0]) + name.Substring(1);
    }
}
