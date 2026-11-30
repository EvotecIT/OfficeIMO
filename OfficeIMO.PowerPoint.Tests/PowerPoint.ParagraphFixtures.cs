using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

internal static class PowerPointParagraphFixtures {
    internal static A.Paragraph ReadFixtureParagraph(this PowerPointParagraph paragraph) =>
        new(Encoding.UTF8.GetString(paragraph.Element.OuterXml()));

    internal static void SetFixtureParagraphProperties(this PowerPointParagraph paragraph, A.ParagraphProperties properties) {
        OfficeXmlNode element = paragraph.Element;
        OfficeXmlNode existing = element.Child(OfficeXmlNamespaces.DrawingML, "pPr");
        element.InsertBefore(OfficeXmlNode.FromSdk(properties), existing.Exists ? existing : element.FirstChild);
        if (existing.Exists) existing.Remove();
        paragraph.OwnerPartRef.MarkEdited();
    }

    internal static void EditFixtureParagraph(this PowerPointParagraph paragraph, Action<A.Paragraph> edit) {
        A.Paragraph markup = paragraph.ReadFixtureParagraph();
        edit(markup);
        OfficeXmlNode element = paragraph.Element;
        while (element.FirstChild.Exists) element.FirstChild.Remove();
        foreach (var child in markup.ChildElements) element.Append(OfficeXmlNode.FromSdk(child.CloneNode(deep: true)));
        paragraph.OwnerPartRef.MarkEdited();
    }
}
