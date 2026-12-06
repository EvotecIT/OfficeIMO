using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    private static readonly OfficeXmlChildOrder NumberingChildOrder = WordXml.ChildOrder(W, "ilvl", "numId", "numberingChange", "ins");

    internal void SetListNumbering(int numberId, int level) {
        OfficeXmlNode numbering = EditParagraphProperties().GetOrAddChild(W, "numPr", WPPrView.Order);
        numbering.GetOrAddChild(W, "ilvl", NumberingChildOrder).SetAttribute(W, "val", level.ToString(CultureInfo.InvariantCulture));
        numbering.GetOrAddChild(W, "numId", NumberingChildOrder).SetAttribute(W, "val", numberId.ToString(CultureInfo.InvariantCulture));
    }
}
