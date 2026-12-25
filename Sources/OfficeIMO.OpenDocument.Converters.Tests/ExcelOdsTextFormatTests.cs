using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsTextFormatTests {
    [Fact]
    public void FormatWordsStayVisibleAndTheStoredValueStaysTheSame() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Alpha").NumberFormat("\"Ref \"@");
        sheet.Cell(2, 1).Value(5).NumberFormat("\"Paid \"0\" pcs\"");
        sheet.AddShape(4, 1, new ExcelShapeOptions {
            TextBox = true, Text = "Boxword", Width = OfficeLength.Points(100), Height = OfficeLength.Points(30)
        });

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));

        OdsCell text = reopened.Sheets[0].Cell(0, 0);
        Assert.Equal("Ref Alpha", text.Text);
        Assert.Equal("Alpha", text.Value.LexicalValue);
        Assert.Equal("\"Paid \"0\" pcs\"", reopened.DataStyles.Single().ToExcelNumberFormatCode());
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "drawing-objects" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }
}
