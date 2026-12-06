using System.Text;
using DocumentFormat.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

internal static class PowerPointTextFixtures {
    internal static string ReadFixtureTextBodyXml(this PowerPointTextBox box) =>
        Encoding.UTF8.GetString(box.BodyElement.OuterXml());

    internal static A.Table ReadFixtureTable(this PowerPointTable table) =>
        new(Encoding.UTF8.GetString(table.TableNode.OuterXml()));

    internal static A.TableCell ReadFixtureCell(this PowerPointTableCell cell) =>
        new(Encoding.UTF8.GetString(cell.Element.OuterXml()));

    internal static void AppendFixtureTextStyle(this PowerPointTextBox box, OpenXmlElement style) {
        box.TextListStyleElement.Append(PowerPointPackageFixture.ReadNode(style));
        box.OwnerPartRef.MarkEdited();
    }

    internal static void AppendFixtureTextStyle(this PowerPointTableCell cell, OpenXmlElement style) {
        cell.TextListStyleElement.Append(PowerPointPackageFixture.ReadNode(style));
        cell.OwnerPartRef.MarkEdited();
    }

    internal static void SetFixtureCellParagraphs(this PowerPointTableCell cell, params A.Paragraph[] paragraphs) {
        OfficeXmlNode body = cell.Element.Child(OfficeXmlNamespaces.DrawingML, "txBody");
        body.RemoveChildren(OfficeXmlNamespaces.DrawingML, "p");
        foreach (A.Paragraph paragraph in paragraphs) body.Append(PowerPointPackageFixture.ReadNode(paragraph));
        cell.OwnerPartRef.MarkEdited();
    }

    internal static void SetFixtureCellProperties(this PowerPointTableCell cell, A.TableCellProperties properties) {
        SetTextProperties(cell.Element, "tcPr", properties);
        cell.OwnerPartRef.MarkEdited();
    }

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
        foreach (var child in markup.ChildElements) element.Append(PowerPointPackageFixture.ReadNode(child.CloneNode(deep: true)));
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
        element.InsertBefore(PowerPointPackageFixture.ReadNode(properties), existing.Exists ? existing : element.FirstChild);
        if (existing.Exists) existing.Remove();
    }
}
