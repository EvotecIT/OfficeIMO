using System.Text;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

internal static class WordListLevelTestExtensions {
    /// <summary>A copy of a list level's markup as an SDK element, for reading properties the public API doesn't expose.</summary>
    internal static Level OpenXmlLevel(this WordListLevel level) =>
        new Level(Encoding.UTF8.GetString(level.Node.OuterXml()));
}
