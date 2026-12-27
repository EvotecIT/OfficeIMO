using System.Xml.Linq;
using OfficeIMO.ContentSafety;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OdsContentSafetyInheritanceTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeepRowAndColumnGroupsRemainInspectableWhenXmlDepthIsRaised(bool columnGroups) {
        OdsDocument document = OdsDocument.Create();
        document.AddSheet("Data").Cell(0, 0).Text("deep grouping payload");
        XElement table = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "table").Single();
        XElement original = columnGroups
            ? table.Elements(OdfNamespaces.Table + "table-column").Single()
            : table.Elements(OdfNamespaces.Table + "table-row").Single();
        original.Remove();
        XElement nested = original;
        XName group = OdfNamespaces.Table + (columnGroups ? "table-column-group" : "table-row-group");
        for (int depth = 0; depth < 2048; depth++) nested = new XElement(group, nested);
        nested.SetAttributeValue(OdfNamespaces.Table + "display", "false");
        if (columnGroups) table.AddFirst(nested);
        else table.Add(nested);
        document.MarkPartDirty("content.xml");

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes()), new OdfLoadOptions { MaxXmlDepth = 2100 }).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenContainer &&
            finding.TextPreview.IndexOf("deep grouping payload", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void ASheetShownAgainOverAHiddenStyleIsNotReported() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("sheet payload");
        document.Package.GetXml("styles.xml").Root!.Element(OdfNamespaces.Office + "styles")!.Add(new XElement(OdfNamespaces.Style + "style",
            new XAttribute(OdfNamespaces.Style + "name", "Concealed"), new XAttribute(OdfNamespaces.Style + "family", "table"),
            new XElement(OdfNamespaces.Style + "table-properties", new XAttribute(OdfNamespaces.Table + "display", "false"))));
        document.MarkPartDirty("styles.xml");
        OdfStyle style = document.Styles.CreateAutomatic(OdfStyleFamily.Table);
        style.ParentStyleName = "Concealed";
        sheet.Element.SetAttributeValue(OdfNamespaces.Table + "style-name", style.Name);
        document.MarkPartDirty("content.xml");

        Assert.True(sheet.Hidden);
        Assert.Contains(document.InspectContentSafety().Findings, finding => finding.Kind == OfficeContentConcealmentKind.HiddenContainer);
        sheet.Hidden = false;

        Assert.False(sheet.Hidden);
        Assert.DoesNotContain(document.InspectContentSafety().Findings, finding => finding.Kind == OfficeContentConcealmentKind.HiddenContainer);
    }

    [Fact]
    public void NestedHiddenColumnGroupConcealsCellText() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("group hidden payload");
        XElement table = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "table").Single();
        table.Elements(OdfNamespaces.Table + "table-column").Remove();
        table.AddFirst(new XElement(OdfNamespaces.Table + "table-column-group",
            new XAttribute(OdfNamespaces.Table + "display", "false"),
            new XElement(OdfNamespaces.Table + "table-column")));
        document.MarkPartDirty("content.xml");

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenContainer &&
            finding.TextPreview.IndexOf("group hidden payload", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void NestedCollapsedColumnConcealsCellText() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("collapsed column payload");
        XElement table = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "table").Single();
        table.Elements(OdfNamespaces.Table + "table-column").Remove();
        table.AddFirst(new XElement(OdfNamespaces.Table + "table-header-columns",
            new XElement(OdfNamespaces.Table + "table-column",
                new XAttribute(OdfNamespaces.Table + "visibility", "collapse"))));
        document.MarkPartDirty("content.xml");

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenContainer &&
            finding.TextPreview.IndexOf("collapsed column payload", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void RowDefaultCellStyleConcealsCellText() {
        OdsDocument document = OdsDocument.Create();
        OdfStyle style = document.Styles.CreateNamed("HiddenCell", OdfStyleFamily.TableCell);
        style.Element.Add(new XElement(OdfNamespaces.Style + "text-properties",
            new XAttribute(OdfNamespaces.Text + "display", "none")));
        document.Package.MarkXmlDirty("styles.xml");
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Row(0).DefaultCellStyleName = style.Name;
        sheet.Cell(0, 0).Text("row style hidden payload");

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.IndexOf("row style hidden payload", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void NestedColumnDefaultCellStyleConcealsCellText() {
        OdsDocument document = OdsDocument.Create();
        OdfStyle style = document.Styles.CreateNamed("HiddenColumnCell", OdfStyleFamily.TableCell);
        style.Element.Add(new XElement(OdfNamespaces.Style + "text-properties",
            new XAttribute(OdfNamespaces.Text + "display", "none")));
        document.Package.MarkXmlDirty("styles.xml");
        OdsSheet sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("column style hidden payload");
        XElement table = document.Package.GetXml("content.xml")
            .Descendants(OdfNamespaces.Table + "table").Single();
        table.Elements(OdfNamespaces.Table + "table-column").Remove();
        table.AddFirst(new XElement(OdfNamespaces.Table + "table-header-columns",
            new XElement(OdfNamespaces.Table + "table-column",
                new XAttribute(OdfNamespaces.Table + "default-cell-style-name", style.Name))));
        document.MarkPartDirty("content.xml");

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.IndexOf("column style hidden payload", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void FamilyDefaultCellStyleConcealsCellText() {
        OdsDocument document = OdsDocument.Create();
        XElement styles = document.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Text + "display", "none"))));
        document.Package.MarkXmlDirty("styles.xml");
        document.AddSheet("Data").Cell(0, 0).Text("family style hidden payload");

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.IndexOf("family style hidden payload", StringComparison.Ordinal) >= 0);
    }

    [Fact]
    public void TransparentCellBackgroundOverridesDarkFamilyDefaultForContrast() {
        OdsDocument document = OdsDocument.Create();
        XElement styles = document.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "table-cell-properties",
                new XAttribute(OdfNamespaces.Fo + "background-color", "#000000"))));
        document.Package.MarkXmlDirty("styles.xml");
        OdfStyle overrideStyle = document.Styles.CreateNamed("TransparentCell", OdfStyleFamily.TableCell);
        overrideStyle.Element.Add(new XElement(OdfNamespaces.Style + "table-cell-properties",
            new XAttribute(OdfNamespaces.Fo + "background-color", "transparent")));
        document.Package.MarkXmlDirty("styles.xml");
        OdsCell cell = document.AddSheet("Data").Cell(0, 0);
        cell.Text("Visible on white");
        cell.StyleName = overrideStyle.Name;

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.LowContrastText &&
            finding.TextPreview.Contains("Visible on white"));
    }

    [Fact]
    public void TransparentTextBackgroundOverridesDarkFamilyDefaultForContrast() {
        OdsDocument document = OdsDocument.Create();
        XElement styles = document.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "background-color", "#000000"))));
        document.Package.MarkXmlDirty("styles.xml");
        OdfStyle overrideStyle = document.Styles.CreateNamed("TransparentText", OdfStyleFamily.TableCell);
        overrideStyle.Element.Add(new XElement(OdfNamespaces.Style + "text-properties",
            new XAttribute(OdfNamespaces.Fo + "background-color", "transparent")));
        document.Package.MarkXmlDirty("styles.xml");
        OdsCell cell = document.AddSheet("Data").Cell(0, 0);
        cell.Text("Visible on white");
        cell.StyleName = overrideStyle.Name;

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.LowContrastText &&
            finding.TextPreview.Contains("Visible on white"));
    }

    [Fact]
    public void TransparentTextBackgroundRevealsUnderlyingCellBackground() {
        OdsDocument document = OdsDocument.Create();
        XElement styles = document.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "table-cell-properties",
                new XAttribute(OdfNamespaces.Fo + "background-color", "#000000")),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "color", "#000000"))));
        document.Package.MarkXmlDirty("styles.xml");
        OdfStyle overrideStyle = document.Styles.CreateNamed("TransparentText", OdfStyleFamily.TableCell);
        overrideStyle.Element.Add(new XElement(OdfNamespaces.Style + "text-properties",
            new XAttribute(OdfNamespaces.Fo + "background-color", "transparent")));
        document.Package.MarkXmlDirty("styles.xml");
        OdsCell cell = document.AddSheet("Data").Cell(0, 0);
        cell.Text("Black on black");
        cell.StyleName = overrideStyle.Name;

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.LowContrastText &&
            finding.TextPreview.Contains("Black on black"));
    }

    [Fact]
    public void TransparentParagraphBackgroundRevealsUnderlyingCellBackground() {
        OdsDocument document = OdsDocument.Create();
        XElement styles = document.Package.GetXml("styles.xml").Root!
            .Element(OdfNamespaces.Office + "styles")!;
        styles.Add(new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", "table-cell"),
            new XElement(OdfNamespaces.Style + "table-cell-properties",
                new XAttribute(OdfNamespaces.Fo + "background-color", "#000000")),
            new XElement(OdfNamespaces.Style + "paragraph-properties",
                new XAttribute(OdfNamespaces.Fo + "background-color", "#ffffff")),
            new XElement(OdfNamespaces.Style + "text-properties",
                new XAttribute(OdfNamespaces.Fo + "color", "#000000"))));
        document.Package.MarkXmlDirty("styles.xml");
        OdfStyle overrideStyle = document.Styles.CreateNamed("TransparentParagraph", OdfStyleFamily.TableCell);
        overrideStyle.Element.Add(new XElement(OdfNamespaces.Style + "paragraph-properties",
            new XAttribute(OdfNamespaces.Fo + "background-color", "transparent")));
        document.Package.MarkXmlDirty("styles.xml");
        OdsCell cell = document.AddSheet("Data").Cell(0, 0);
        cell.Text("Black on black paragraph");
        cell.StyleName = overrideStyle.Name;

        OfficeContentSafetyReport report = OdfDocument.Load(new MemoryStream(document.ToBytes())).InspectContentSafety();
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.LowContrastText &&
            finding.TextPreview.Contains("Black on black paragraph"));
    }
}
