using System.Globalization;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// Reports document content the PDF does not show as Word does: comments, which are never
        /// drawn, and equations, which are written as their linear text instead of being typeset.
        /// </summary>
        private static void ReportNativeContentFidelity(WordDocument document, WordPdfExportOptions options) {
            if (document.DocumentNode().IsNone) return;
            ReportNativeOmittedComments(document, options);
            ReportNativeLinearEquations(document, options);
        }

        private static void ReportNativeOmittedComments(WordDocument document, WordPdfExportOptions options) {
            OfficeXmlNode comments = document.CommentsNode();
            if (comments.IsNone) return;
            int count = comments.WElements("comment").Count();
            if (count == 0) return;

            string message = count.ToString(CultureInfo.InvariantCulture) +
                " comment(s), replies included, are not shown in the PDF. The commented text is kept without the comment balloons.";
            AddNativeExportWarning(options, "comments-omitted", "comments", message);
        }

        private static void ReportNativeLinearEquations(WordDocument document, WordPdfExportOptions options) {
            int count = 0;
            foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
                foreach (OfficeXmlNode element in root.DescendantElements()) {
                    if (!element.Is(WordXml.M, "oMath") || IsNestedNativeEquation(element)) continue;
                    if (!IsNativeEquationVisibleInView(element)) continue;
                    // An equation without linear text is reported by the unsupported-equation diagnostics.
                    if (string.IsNullOrWhiteSpace(WordConverterNodes.MathText(element))) continue;
                    count++;
                }
            }
            if (count == 0) return;

            string message = count.ToString(CultureInfo.InvariantCulture) +
                " equation(s) are written as linear text (for example x^(2) and (a)/(b)) because the PDF export does not typeset OMML.";
            AddNativeExportWarning(options, "native-equation-linear-text", "equations", message);
        }

        private static bool IsNestedNativeEquation(OfficeXmlNode equation) {
            for (OfficeXmlNode ancestor = equation.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                if (ancestor.Is(WordXml.M, "oMath")) return true;
            }
            return false;
        }

        private static bool IsNativeEquationVisibleInView(OfficeXmlNode equation) {
            if (CurrentNativeTrackedChangeView == WordPdfTrackedChangeView.Markup) return true;
            for (OfficeXmlNode ancestor = equation.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                if (ancestor.IsTrackedChangeContainer() && ancestor.LocalName is "del" or "moveFrom") return false;
            }
            return true;
        }
    }
}
