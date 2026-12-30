using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        private static readonly HashSet<string> EquationFrames = new(StringComparer.Ordinal) {
            "acc", "bar", "borderBox", "box", "d", "eqArr", "f", "func", "groupChr", "limLow", "limUpp", "m", "nary", "phant", "rad",
            "sPre", "sSub", "sSubSup", "sSup"
        };

        /// <summary>
        /// Gives the frames of added and removed equations (brackets, fractions, roots, matrices) formatting of their own. Word
        /// keeps the revision of a frame there: without it, removing the equation takes the text and leaves the empty frame.
        /// </summary>
        private static void FormatTrackedEquationFrames(OfficeXmlNode container) {
            foreach (OfficeXmlNode equation in container.DescendantElements(OfficeXmlNamespaces.Math, "oMath").ToList()) {
                if (!AncestorW(equation, "ins").Exists && !AncestorW(equation, "del").Exists) continue;
                foreach (OfficeXmlNode frame in equation.DescendantElements(excludeUnknownContent: false)
                             .Where(node => node.NamespaceId == OfficeXmlNamespaces.Math && EquationFrames.Contains(node.LocalName)).ToList()) {
                    OfficeXmlNode properties = frame.Child(OfficeXmlNamespaces.Math, frame.LocalName + "Pr");
                    if (properties.IsNone) properties = frame.InsertBefore(frame.CreateElement(OfficeXmlNamespaces.Math, frame.LocalName + "Pr"), frame.FirstChild);
                    OfficeXmlNode control = properties.Child(OfficeXmlNamespaces.Math, "ctrlPr");
                    if (control.IsNone) control = properties.Append(properties.CreateElement(OfficeXmlNamespaces.Math, "ctrlPr"));
                    if (control.FirstChild.Exists) continue;
                    OfficeXmlNode fonts = control.Append(control.CreateElement(W, "rPr")).Append(control.CreateElement(W, "rFonts"));
                    fonts.SetAttribute(W, "ascii", "Cambria Math");
                    fonts.SetAttribute(W, "hAnsi", "Cambria Math");
                }
            }
        }
    }
}
