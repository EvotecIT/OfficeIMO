using System.Text;
using DocumentFormat.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

internal static class PowerPointTextFixtures {
    internal static A.Paragraph ReadFixtureParagraph(this PowerPointParagraph paragraph) =>
        new(Encoding.UTF8.GetString(paragraph.Element.OuterXml()));

    internal static void SetFixtureParagraphProperties(this PowerPointParagraph paragraph, A.ParagraphProperties properties) {
        SetTextProperties(paragraph.Element, "pPr", properties);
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

    internal static A.RunProperties? ReadFixtureRunProperties(this PowerPointTextRun run) =>
        run.PropertiesElement is { Exists: true } properties
            ? new A.RunProperties(Encoding.UTF8.GetString(properties.OuterXml()))
            : null;

    internal static void SetFixtureRunProperties(this PowerPointTextRun run, A.RunProperties properties) {
        SetTextProperties(run.Element, "rPr", properties);
        run.OwnerPartRef.MarkEdited();
    }

    internal static void EditFixtureRunProperties(this PowerPointTextRun run, Action<A.RunProperties> edit) {
        A.RunProperties properties = run.ReadFixtureRunProperties() ?? new A.RunProperties();
        edit(properties);
        run.SetFixtureRunProperties(properties);
    }

    private static void SetTextProperties(OfficeXmlNode element, string localName, OpenXmlElement properties) {
        OfficeXmlNode existing = element.Child(OfficeXmlNamespaces.DrawingML, localName);
        element.InsertBefore(OfficeXmlNode.FromSdk(properties), existing.Exists ? existing : element.FirstChild);
        if (existing.Exists) existing.Remove();
    }
}
