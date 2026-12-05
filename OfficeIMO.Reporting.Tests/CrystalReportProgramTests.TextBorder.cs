using System.Data;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DormantNativeTextBorderColorKeepsTheTextWithoutPaintingABorder() {
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Special line");
        var options = new ReportRunOptions { Data = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = ReadBorder(top: 0).Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var text = Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(prepared.Pages).Items));
        Assert.Equal("Special line", text.Value);
        Assert.False(text.Appearance.Frame);
        Assert.Equal(ReportLineStyle.None, text.Decoration.Top);
        using var pdf = new MemoryStream();
        prepared.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var drawing = rendered.Render.Drawing(1);
        var background = Assert.Single(drawing.Shapes);
        Assert.Equal((0d, 0d, drawing.Width, drawing.Height),
            (background.X, background.Y, background.Shape.Width, background.Shape.Height));
        Assert.Null(background.Shape.StrokeColor);

        var unsupported = Assert.Throws<ReportException>(() => ReadBorder(top: 1).Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", unsupported.Code);
        Assert.Contains("Unqualified border color", unsupported.Message);

        static ReportDefinition ReadBorder(byte top) {
            byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
                includePageHeader: false, includeReportFooter: false, detailBorder: (0x00e0e0e0, top))];
            using var source = BlankSectionReport(contents);
            return CrystalReportImport.LoadReport(source, [], useSavedData: false, 360).Definition;
        }
    }
}
