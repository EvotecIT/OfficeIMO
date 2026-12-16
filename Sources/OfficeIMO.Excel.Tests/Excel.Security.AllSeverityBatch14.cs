using System.Data;
using System.Text;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.VariantTypes;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelAllSeverityBatch14SecurityTests {
    [Fact]
    public void DirectDataSetFastSaveHonorsSignedWorkbookMutationPolicy() {
        var table = new DataTable("Data");
        table.Columns.Add("Value", typeof(string));
        table.Rows.Add("safe");
        var dataSet = new DataSet("Export");
        dataSet.Tables.Add(table);

        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        document.InsertDataSet(dataSet, autoFit: false);
        document.Package.AddPartNamed(null, "/_xmlsignatures/origin.sigs", "application/vnd.openxmlformats-package.digital-signature-origin",
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin", null, OfficeIMO.Excel.OpenXml.ExcelPartKind.DigitalSignatureOrigin);

        Assert.Throws<ExcelSignedWorkbookMutationException>(() => document.ToBytes());
    }

    [Fact]
    public void CustomFormulaDoesNotInvokeCallbackForNonFiniteArguments() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        int callbackCount = 0;
        document.Calculation.RegisterCustomFunction("ECHOFINITE", (_, arguments) => {
            callbackCount++;
            return arguments[0];
        });
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Formula("ECHOFINITE(1E309)");

        Exception? exception = Record.Exception(() => document.Calculate());

        Assert.Null(exception);
        Assert.Equal(0, callbackCount);
    }

    [Fact]
    public void HeaderFooterPathFieldsRequireExplicitExportOptIn() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-header-path-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        string workbookPath = Path.Combine(root, "report.xlsx");
        try {
            using ExcelDocument document = ExcelDocument.Create(workbookPath);
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("body");
            sheet.PageSetup.Header.Left.Text = "Path &[Path] &Z";

            string defaultSvg = Encoding.UTF8.GetString(Assert.Single(sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:AZ2",
                    PageBreaks = ExcelImageExportPageBreaks.Manual
                })).Bytes);
            string optedInSvg = Encoding.UTF8.GetString(Assert.Single(sheet.ToImages(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:AZ2",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    Content = ExcelImageExportContent.Default | ExcelImageExportContent.HeaderFooterWorkbookPath
                })).Bytes);

            Assert.DoesNotContain(root, defaultSvg, StringComparison.Ordinal);
            Assert.Contains(root, optedInSvg, StringComparison.Ordinal);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, true);
        }
    }

    [Fact]
    public void LoadSkipsMalformedCustomPropertiesAndRetainsValidOnes() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-custom-property-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument document = ExcelDocument.Create(path)) {
                document.CustomProperties.Set("Valid", new OfficeCustomProperty("retained"));
                document.AddSheet("Data").Cell(1, 1).Value("body");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(path, true)) {
                CustomFilePropertiesPart part = package.CustomFilePropertiesPart!;
                part.Properties!.Append(new CustomDocumentProperty(new VTInt32("not-an-integer")) {
                    FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
                    PropertyId = 99,
                    Name = "Malformed"
                });
                part.Properties.Save();
            }

            using ExcelDocument loaded = ExcelDocument.Load(path);
            Assert.Equal("retained", loaded.CustomProperties["Valid"].Text);
            Assert.False(loaded.CustomProperties.ContainsKey("Malformed"));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
