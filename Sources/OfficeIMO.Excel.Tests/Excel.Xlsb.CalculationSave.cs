using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Utilities;
using System.Xml.Linq;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;
using OfficeIMO.OpenXml.Internal;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelXlsbCalculationSaveTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Workbook_calculation_writer_ignores_settings_inside_extension_markup(bool hasDirectSettings) {
        string direct = hasDirectSettings ? """<calcPr calcId="42"/>""" : string.Empty;
        byte[] markup = Encoding.UTF8.GetBytes($"""
        <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                  xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
          <mc:AlternateContent>
            <mc:Choice Requires="x14"><calcPr calcMode="invalid-choice"/></mc:Choice>
            <mc:Fallback><calcPr calcMode="invalid-fallback"/></mc:Fallback>
          </mc:AlternateContent>
          {direct}
          <extLst><ext uri="urn:example"><calcPr calcMode="invalid-extension"/></ext></extLst>
        </workbook>
        """);
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        var workbook = new OfficeXmlNode(tree, tree.Root);
        using var output = new MemoryStream();
        XlsbCalculationPropertiesWriter.Write(output,
            XlsbWorkbookMarkup.Child(workbook, XlsbCalculationPropertiesProjector.ElementName));
        output.Position = 0;
        IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(output);
        if (hasDirectSettings) {
            XlsbRecord record = Assert.Single(records);
            Assert.Equal(157, record.Type);
            Assert.Equal(42, record.Data[0]);
        } else {
            Assert.Empty(records);
        }
    }

    [Theory]
    [InlineData("formula1")]
    [InlineData("formula2")]
    [InlineData("cfRule")]
    [InlineData("sparkline")]
    public void Retained_sheet_references_normalize_supported_office_2010_formula_parents(string parent) {
        const string excel2006 = "http://schemas.microsoft.com/office/excel/2006/main";
        string formula = $"<x14:{parent}><xm:f>'New Name'!A1</xm:f></x14:{parent}>";
        var (uri, payload) = parent switch {
            "sparkline" => ("{05C60535-1F16-4FD2-B633-F4F36F0B64E0}",
                $"<x14:sparklineGroups><x14:sparklineGroup><x14:sparklines>{formula}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups>"),
            "cfRule" => ("{78C0D931-6437-407D-A8EE-F0AAD7539E65}",
                $"<x14:conditionalFormattings><x14:conditionalFormatting>{formula}</x14:conditionalFormatting></x14:conditionalFormattings>"),
            _ => ("{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}",
                $"<x14:dataValidations><x14:dataValidation>{formula}</x14:dataValidation></x14:dataValidations>")
        };
        byte[] markup = Encoding.UTF8.GetBytes($"""
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                       xmlns:xm="{excel2006}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <extLst>
                <ext uri="{uri}">{payload}</ext>
                <ext uri="urn:officeimo:opaque">{payload}</ext>
              </extLst>
            </worksheet>
            """);
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        var root = new OfficeXmlNode(tree, tree.Root);
        var renames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["New Name"] = "Old Name" };

        byte[] original = root.OuterXmlPreservingMarkup();
        foreach (OfficeXmlNode source in new[] { root, root.FirstChild }) {
            OfficeXmlNode normalized = ExcelPackageReferenceNormalizer.Copy(source, renames);
            XNamespace xm = excel2006;
            var copy = XElement.Parse(Encoding.UTF8.GetString(normalized.OuterXmlPreservingMarkup()));
            Assert.Equal(new[] { "'Old Name'!A1", "'New Name'!A1" }, copy.Descendants(xm + "f").Select(element => element.Value));
        }
        Assert.Equal(original, root.OuterXmlPreservingMarkup());
    }

    [Fact]
    public void Import_and_unchanged_native_save_keep_the_workbook_on_the_owned_package() {
        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        using var seed = ExcelDocument.Create();
        ExcelSheet sample = seed.AddSheet("Data");
        sample.Cell(1, 1).SetValue(123);
        sample.Cell(2, 1).SetValue("Sample");
        byte[] nativeBytes = seed.ToBytes(options);

        using var source = new MemoryStream(nativeBytes, writable: false);
        using ExcelDocument document = ExcelDocument.Load(source);
        Assert.True(document.IsPackageDeferred);
        ExcelSheet imported = Assert.Single(document.Sheets);
        Assert.Equal("Data", imported.Name);

        using var destination = new MemoryStream();
        document.Save(destination, options);
        Assert.Equal(nativeBytes, destination.ToArray());
        Assert.Empty(document.DeferredPackageOpenings);
    }

    [Fact]
    public void Imported_scalar_edits_are_written_and_adopted_without_opening_the_sdk() {
        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        using var seed = ExcelDocument.Create();
        ExcelSheet seedSheet = seed.AddSheet("Data");
        seedSheet.Cell(1, 1).SetValue(123);
        seedSheet.Cell(2, 1).SetValue("Sample");

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(seed.ToBytes(options)));
        ExcelSheet imported = Assert.Single(document.Sheets);
        imported.Cell(1, 1).SetValue(456);
        imported.Cell(3, 1).SetValue(true);
        byte[] edited = document.ToBytes(options);

        Assert.Empty(document.DeferredPackageOpenings);
        Assert.Equal(edited, document.ToBytes(options));
        Assert.Empty(document.DeferredPackageOpenings);
        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(edited));
        ExcelSheet result = Assert.Single(reloaded.Sheets);
        Assert.Equal(456, result.Cell(1, 1).GetValue<int>());
        Assert.Equal("Sample", result.Cell(2, 1).GetValue<string>());
        Assert.True(result.Cell(3, 1).GetValue<bool>());
    }

    [Theory]
    [InlineData("evaluate", false)]
    [InlineData("clear", false)]
    [InlineData("dirty", false)]
    [InlineData("full", false)]
    [InlineData("evaluate", true)]
    [InlineData("clear", true)]
    [InlineData("dirty", true)]
    [InlineData("full", true)]
    public void Save_calculation_policy_preserves_native_chart_and_VBA_graphs(string mode, bool encryptedOutput) {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xlsb");
        using var document = ExcelDocument.Load(new MemoryStream(File.ReadAllBytes(path)));
        var sheet = document.Sheets[0]; sheet.Cell(200, 4).SetFormula("1+2");
        ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "D200").ValueText = "99";
        var options = new ExcelSaveOptions {
            EvaluateFormulasBeforeSave = mode == "evaluate", ClearCachedFormulaResultsBeforeSave = mode == "clear",
            MarkFormulasDirtyBeforeSave = mode == "dirty", ForceFullCalculationOnOpen = mode == "full"
        };
        using var output = new MemoryStream();
        if (encryptedOutput) document.SaveEncrypted(output, "test-password", ExcelFileFormat.Xlsb, options);
        else document.Save(output, ExcelFileFormat.Xlsb, options);
        using var loaded = encryptedOutput ? ExcelDocument.LoadEncrypted(output, "test-password") : ExcelDocument.Load(output);
        Assert.Equal(4, OfficeIMO.Excel.OpenXml.ExcelPartRef.ChartsheetParts(loaded).Count());
        Assert.Equal(document.ExtractMacros(), loaded.ExtractMacros());
        var cell = loaded.Sheets[0].TryGetExistingCell(200, 4)!;
        Assert.Equal("1+2", cell.CellFormula?.Text);
        if (mode == "clear") Assert.Equal(string.Empty, loaded.Sheets[0].GetCellText(cell));
        else Assert.Equal(mode == "evaluate" ? "3" : "99", cell.ValueText);
        if (mode != "evaluate") {
            Assert.True(loaded.WorkbookRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "calcPr").BooleanAttribute("fullCalcOnLoad"));
            var native = XlsbWorkbookReader.Load(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })).Worksheets[0].Cells.Single(item => item.Row == 200 && item.Column == 4);
            Assert.Equal(2, native.FormulaPayloadBytes![0] & 3);
        }
    }

    [Fact]
    public void Fresh_workbooks_and_document_level_calculation_settings_apply_to_native_saves() {
        using var seed = ExcelDocument.Create(); var sheet = seed.AddSheet("Data");
        sheet.Cell(1, 1).SetFormula("1+2"); sheet.RecalculateSupportedFormulas();
        byte[] cleared = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb,  ClearCachedFormulaResultsBeforeSave = true });
        using var blank = ExcelDocument.Load(new MemoryStream(cleared));
        Assert.Equal(string.Empty, blank.Sheets[0].GetCellText(blank.Sheets[0].TryGetExistingCell(1, 1)!));
        Assert.True(blank.WorkbookRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "calcPr").BooleanAttribute("fullCalcOnLoad"));
        blank.Calculation.EvaluateFormulasBeforeSave = true;
        using var calculated = ExcelDocument.Load(new MemoryStream(blank.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        Assert.Equal(3D, calculated.Sheets[0].Cell(1, 1).GetValue<double>());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Clearing_opaque_native_formula_cache_keeps_tokens_on_a_subsequent_edit(bool encryptedOutput) {
        using var seed = ExcelDocument.Create(); var sheet = seed.AddSheet("Data");
        sheet.Cell(1, 1).SetFormula("1+2"); sheet.RecalculateSupportedFormulas();
        byte[] source = seed.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        byte[] refError = { 0x4A, 0, 0, 0, 0, 0, 0 }; // Valid BIFF12 PtgRefErrV, deliberately outside the text projection subset.
        using var edited = new MemoryStream(); edited.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(edited, ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.GetEntry("xl/worksheets/sheet1.bin")!;
            IReadOnlyList<XlsbRecord> records;
            using (var input = entry.Open()) records = XlsbRecordReader.ReadAll(input);
            using var output = new MemoryStream();
            foreach (var record in records) {
                byte[] payload = record.Data;
                if (record.Type == 9) {
                    payload = new byte[22 + refError.Length + 4]; Buffer.BlockCopy(record.Data, 0, payload, 0, 18);
                    BitConverter.GetBytes(refError.Length).CopyTo(payload, 18); refError.CopyTo(payload, 22);
                }
                XlsbRecordWriter.Write(output, record.Type, payload);
            }
            entry.Delete(); using var target = archive.CreateEntry("xl/worksheets/sheet1.bin").Open(); byte[] bytes = output.ToArray(); target.Write(bytes, 0, bytes.Length);
        }
        using var document = ExcelDocument.Load(new MemoryStream(edited.ToArray()));
        Assert.Null(ExcelWorksheetScan.Cells(document.Sheets[0].GetOrCreateSheetData()).Single().CellFormula);
        using var cleared = new MemoryStream();
        var options = new ExcelSaveOptions { ClearCachedFormulaResultsBeforeSave = true };
        if (encryptedOutput) document.SaveEncrypted(cleared, "test-password", ExcelFileFormat.Xlsb, options); else document.Save(cleared, ExcelFileFormat.Xlsb, options);
        using var readback = encryptedOutput ? ExcelDocument.LoadEncrypted(cleared, "test-password") : ExcelDocument.Load(cleared);
        var first = XlsbWorkbookReader.Load(readback.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })).Worksheets[0].Cells.Single();
        Assert.Equal(refError, first.FormulaBytes); Assert.Equal(string.Empty, first.Value);
        document.Sheets[0].Cell(2, 1).SetValue("later edit");
        var second = XlsbWorkbookReader.Load(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })).Worksheets[0].Cells.Single(cell => cell.Row == 1);
        Assert.Equal(refError, second.FormulaBytes); Assert.Equal(string.Empty, second.Value);
    }
}
