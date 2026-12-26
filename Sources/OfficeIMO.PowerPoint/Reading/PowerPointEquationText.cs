using System.Text;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Finds the equations (<c>a14:m</c>) of a text paragraph and writes them on one line, in the notation Word equations
    /// are exported with.
    /// </summary>
    internal static class PowerPointEquationText {
        internal const string Namespace = "http://schemas.microsoft.com/office/drawing/2010/main";

        internal static bool IsEquation(OfficeXmlNode paragraphChild) =>
            paragraphChild.LocalName == "m" && paragraphChild.NamespaceUri == Namespace;

        internal static string Read(OfficeXmlNode equation) => PlainLetters(OfficeMathText.GetText(equation));

        // PowerPoint stores the slanted and bold letters of an equation as mathematical characters, which a search for the
        // plain letters does not find.
        private static string PlainLetters(string text) {
            StringBuilder? plain = null;
            for (int index = 0; index < text.Length; index++) {
                bool mathematical = text[index] == '\ud835' && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]);
                if (!mathematical && text[index] != '\u210e') {
                    plain?.Append(text[index]);
                    continue;
                }
                plain ??= new StringBuilder(text, 0, index, text.Length);
                plain.Append(mathematical ? text.Substring(index++, 2).Normalize(NormalizationForm.FormKC) : "h");
            }
            return plain?.ToString() ?? text;
        }
    }
}

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeMathText {
        internal static partial IEnumerable<OfficeXmlNode> MathChildren(OfficeXmlNode element) =>
            OfficeIMO.PowerPoint.PowerPointSlide.ShownElements(element);
    }
}
