using OfficeIMO.Drawing;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Converts between Word's native OMML and the reusable OfficeIMO math expression tree.</summary>
    public static class WordMathMarkup {
        /// <summary>Serializes a shared expression as inline <c>m:oMath</c> or display <c>m:oMathPara</c> markup.</summary>
        public static string ToOmml(OfficeMathExpression expression, bool display = false) => WordMath.ToOmml(expression, display);

        /// <summary>Parses an inline or display OMML fragment into the reusable math expression tree.</summary>
        public static OfficeMathExpression FromOmml(string omml) => FromOmml(omml, OfficeMathMarkup.DefaultMaximumParseDepth);

        /// <summary>Parses OMML with a hard nesting-depth limit.</summary>
        public static OfficeMathExpression FromOmml(string omml, int maximumDepth) {
            ArgumentException.ThrowIfNullOrWhiteSpace(omml);
            ArgumentOutOfRangeException.ThrowIfLessThan(maximumDepth, 1);
            OfficeMathMarkup.ValidateXmlDepth(omml, maximumDepth);
            OfficeXmlNode root = ParseFragment(omml);
            if (root.Is(OfficeXmlNamespaces.Math, "oMath") || root.Is(OfficeXmlNamespaces.Math, "oMathPara"))
                return WordMath.ToExpression(root);
            throw new FormatException("The OMML root must be m:oMath or m:oMathPara.");
        }

        /// <summary>Reads an equation fragment before it is attached to a document.</summary>
        internal static OfficeXmlNode ParseAuthoredEquation(string omml) {
            try {
                OfficeMathMarkup.ValidateXmlDepth(omml, OfficeMathMarkup.DefaultMaximumParseDepth);
            } catch (FormatException exception) when (exception.InnerException is System.Xml.XmlException) {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exception.InnerException!).Throw();
            }
            OfficeXmlNode root = ParseFragment(omml);
            if (!root.Is(OfficeXmlNamespaces.Math, "oMath") && !root.Is(OfficeXmlNamespaces.Math, "oMathPara"))
                throw new ArgumentException("The OMML root must be m:oMath or m:oMathPara.", nameof(omml));

            WordMath.ValidateAuthoredElements(root, nameof(omml));
            return root;
        }

        internal static OfficeXmlNode ParseFragment(string omml) {
            byte[] bytes = Encoding.UTF8.GetBytes(omml);
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
            return new OfficeXmlNode(tree, tree.Root);
        }
    }
}
