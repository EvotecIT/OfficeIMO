using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void PackagedChildWithAPrinterMarginAllowanceKeepsTheParentPlacementWidth() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, positioned: true,
            underlaidHeaderLeft: 3200, childDefaultPrinterForm: true);
        var (definition, _) = CrystalReportImport.LoadReport(source, new byte[16], true, 240);
        var package = RdlWriter.BuildPackage(definition, OfficeConversionLossPolicy.Allow, default);

        using var manifest = new MemoryStream(package.Manifest);
        var part = Assert.Single(XDocument.Load(manifest).Root!.Elements("Subreport"));
        XDocument child = XDocument.Load(new MemoryStream(package.Reports.Single(report => report.File == (string?)part.Attribute("file")).Bytes));
        XNamespace ns = child.Root!.Name.Namespace;
        var section = Assert.Single(child.Descendants(ns + "ReportSection"));
        Assert.Equal("270pt", (string?)section.Element(ns + "Width"));
        Assert.Equal("0pt", (string?)section.Element(ns + "Page")!.Element(ns + "RightMargin"));
    }

    /// <summary>Page records for a Crystal definition printed with the default printer form, which has a right-margin allowance.</summary>
    private static byte[] DefaultPrinterFormPage() {
        byte[] printerSetup = [
            0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 1, 0, 0, 0, 0, 0, 4, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1,
            0, 0, 0, 0, 57, 81, 7, 0, 0, 0, 0, 0, 1, 0, 0, 0,
            0, 0, 249, 101, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 1, 0,
            1, 0, 1, 0, 0, 0, 0
        ];
        return [
            .. Record(0x0066, new byte[3], Dword(200), Dword(200), Dword(200), Dword(200), printerSetup),
            .. Record(0x0005, Word(1)),
            .. Record(0x0007, Dword(0x11203), Word(1), Word(9), Word(15), Word(0), Name("crPaperSizeDefault")),
            .. Record(0x0006),
            .. Record(0x018e, Dword(11899), Dword(16838), UnsetTextReferences(4), Word(1))
        ];
    }
}
