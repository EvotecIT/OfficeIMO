using System.Globalization;
using System.Text;

namespace OfficeIMO.Core.Internal;

/// <summary>Writes file paths as Markdown link targets.</summary>
internal static class OfficeMarkdownLinkPath {
    /// <summary>Encodes the characters of a file path that would end or change a Markdown link.</summary>
    internal static string Encode(string path) {
        var encoded = new StringBuilder(path.Length);
        foreach (char character in path) {
            if (character <= ' ' || "%()<>[]#?\"".IndexOf(character) >= 0) {
                encoded.Append('%').Append(((int)character).ToString("X2", CultureInfo.InvariantCulture));
            } else {
                encoded.Append(character);
            }
        }
        return encoded.ToString();
    }
}
