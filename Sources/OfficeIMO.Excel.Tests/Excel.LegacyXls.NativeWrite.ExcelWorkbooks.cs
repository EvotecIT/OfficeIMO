using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Saves workbooks with the markup Excel itself writes as .xls, under the default policy that refuses any loss.</summary>
    public class ExcelLegacyXlsExcelWorkbooks {
        private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        [Fact]
        public void SavesTheSettingsExcelAddsToEveryWorkbook() {
            byte[] xls = SaveAsXls(
                sheet: """
                    <sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Name</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row></sheetData>
                    <sheetProtection sheet="0" formatCells="0"/>
                    <autoFilter ref="A1:A2" xr:uid="{00000000-0001-0000-0000-000000000000}" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"/>
                    """,
                properties: "<workbookPr filterPrivacy=\"1\"/>",
                workbook: """
                    <definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$A$2</definedName></definedNames>
                    <calcPr calcId="191029" calcCompleted="0" concurrentCalc="0"/>
                    <extLst><ext uri="{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"><xcalcf:calcFeatures xmlns:xcalcf="http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"><xcalcf:feature name="microsoft.com:RD"/></xcalcf:calcFeatures></ext></extLst>
                    """,
                styles: """
                    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
                    <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="darkUp"><fgColor auto="1"/><bgColor auto="1"/></patternFill></fill></fills>
                    <borders count="1"><border/></borders>
                    <cellXfs count="2"><xf/><xf fillId="2" applyFill="1"/></cellXfs>
                    """);

            using LegacyXlsLoadResult result = Reopen(xls);
            XElement workbook = Part(result.Document, "xl/workbook.xml");
            Assert.Equal("1", (string?)workbook.Element(Main + "workbookPr")?.Attribute("filterPrivacy"));
            XElement worksheet = Part(result.Document, "xl/worksheets/sheet1.xml");
            Assert.Equal("1", (string?)worksheet.Element(Main + "sheetCalcPr")?.Attribute("fullCalcOnLoad"));
            Assert.Equal("A1:A2", (string?)worksheet.Element(Main + "autoFilter")?.Attribute("ref"));
            Assert.Null(worksheet.Element(Main + "sheetProtection"));
            LegacyXlsCell filled = result.Workbook.Worksheets[0].Cells.Single(cell => cell.Row == 1);
            Assert.Equal((byte)8, result.Workbook.CellFormats[filled.StyleIndex].FillPattern);
        }

        [Fact]
        public void CallsFunctionsNewerThanTheFormatByName() {
            string[] formulas = {
                "IFERROR(A1/0,-1)",
                "SUMIFS(A1:A3,A1:A3,\">1\")+SUM(A1:A3)",
                "_xlfn.XLOOKUP(2,A1:A3,A1:A3)",
                "NETWORKDAYS.INTL(A1,A2)",
                "GCD(A2,EDATE(A1,1))",
                "RANDBETWEEN(1,1)"
            };
            byte[] xls = SaveAsXls("<sheetData>" + string.Concat(formulas.Select((formula, index) =>
                $"<row r=\"{index + 1}\"><c r=\"A{index + 1}\"><v>{index + 1}</v></c><c r=\"B{index + 1}\"><f>{new XText(formula)}</f><v>1</v></c></row>")) + "</sheetData>");

            // The name record Excel writes for the function: hidden, a function, and #NAME? as its formula.
            byte[] name = [0x0b, 0x00, 0x00, 0x0d, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, .. Encoding.ASCII.GetBytes("_xlfn.IFERROR"), 0x1c, 0x1d];
            Assert.True(xls.AsSpan().IndexOf(name) > 0);

            using LegacyXlsLoadResult result = Reopen(xls);
            XElement worksheet = Part(result.Document, "xl/worksheets/sheet1.xml");
            Assert.Equal(formulas, worksheet.Descendants(Main + "f").Select(formula => formula.Value));
            Assert.Null(Part(result.Document, "xl/workbook.xml").Element(Main + "definedNames"));
        }

        [Fact]
        public void RefusesAnAddInFunctionInAConditionalFormattingRule() {
            // An external name isn't allowed in the formula of a rule.
            Assert.Throws<OfficeConversionException>(() => SaveAsXls(
                "<sheetData/><conditionalFormatting sqref=\"A1\"><cfRule type=\"expression\" priority=\"1\"><formula>GCD(A1,4)=2</formula></cfRule></conditionalFormatting>"));
        }

        [Fact]
        public void WritesTheFormatsOfConditionalFormattingRules() {
            byte[] xls = SaveAsXls(
                sheet: "<sheetData/><conditionalFormatting sqref=\"A1:A9\">" + string.Concat(Enumerable.Range(0, 5).Select(index =>
                    $"<cfRule type=\"cellIs\" dxfId=\"{index}\" priority=\"{index + 1}\" operator=\"equal\"><formula>{index}</formula></cfRule>")) + "</conditionalFormatting>",
                styles: """
                    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
                    <fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>
                    <cellXfs count="1"><xf/></cellXfs>
                    <dxfs count="5">
                      <dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>
                      <dxf><font><b/><i/><strike/><u val="double"/><color rgb="FF9C0006"/></font></dxf>
                      <dxf><border><left style="thin"><color rgb="FF123456"/></left><bottom style="double"><color rgb="FF654321"/></bottom></border></dxf>
                      <dxf><fill><patternFill patternType="darkUp"><fgColor rgb="FF00B050"/><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf>
                      <dxf><font><b/></font><fill><patternFill patternType="solid"><fgColor indexed="64"/><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>
                    </dxfs>
                    """);

            using LegacyXlsLoadResult result = Reopen(xls);
            IReadOnlyList<LegacyXlsConditionalFormatting> rules = result.Workbook.Worksheets[0].ConditionalFormattings;
            Assert.Equal(new[] { "0", "1", "2", "3", "4" }, rules.Select(rule => rule.Formula1));

            XElement[] formats = Part(result.Document, "xl/styles.xml").Element(Main + "dxfs")!.Elements(Main + "dxf").ToArray();
            XElement[] projected = Part(result.Document, "xl/worksheets/sheet1.xml").Descendants(Main + "cfRule")
                .OrderBy(rule => (string?)rule.Element(Main + "formula"))
                .Select(rule => formats[(int)rule.Attribute("dxfId")!]).ToArray();
            string? Color(int rule, string element) => (string?)projected[rule].Descendants(Main + element).SelectMany(node =>
                node.Attribute("rgb") != null ? new[] { node } : node.Elements(Main + "color")).FirstOrDefault()?.Attribute("rgb");
            Assert.Equal("FFFFC7CE", Color(0, "bgColor"));
            Assert.Equal("FF9C0006", Color(1, "font"));
            Assert.All(new[] { "b", "i", "strike" }, element => Assert.Single(projected[1].Descendants(Main + element)));
            Assert.Equal("double", (string?)projected[1].Descendants(Main + "u").Single().Attribute("val"));
            Assert.Equal(("FF123456", "FF654321"), (Color(2, "left"), Color(2, "bottom")));
            Assert.Equal("double", (string?)projected[2].Descendants(Main + "bottom").Single().Attribute("style"));
            Assert.Equal(("FF00B050", "FFFFFF00"), (Color(3, "fgColor"), Color(3, "bgColor")));
            Assert.Equal("FFC6EFCE", Color(4, "bgColor"));
            Assert.Single(projected[4].Descendants(Main + "b"));
        }

        [Fact]
        public void KeepsWhatAConditionalFormattingRuleTurnsOff() {
            byte[] xls = SaveAsXls(
                sheet: "<sheetData/><conditionalFormatting sqref=\"A1:A9\">" + string.Concat(Enumerable.Range(0, 2).Select(index =>
                    $"<cfRule type=\"cellIs\" dxfId=\"{index}\" priority=\"{index + 1}\" operator=\"equal\"><formula>{index}</formula></cfRule>")) + "</conditionalFormatting>",
                styles: """
                    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
                    <fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>
                    <cellXfs count="1"><xf/></cellXfs>
                    <dxfs count="2">
                      <dxf><font><b val="0"/><strike val="0"/></font><border><left style="none"/></border></dxf>
                      <dxf><font/><fill><patternFill patternType="solid"/></fill></dxf>
                    </dxfs>
                    """);

            using LegacyXlsLoadResult result = Reopen(xls);
            XElement format = Assert.Single(Part(result.Document, "xl/styles.xml").Element(Main + "dxfs")!.Elements(Main + "dxf"));
            Assert.All(new[] { "b", "strike" }, element => Assert.Equal("0", (string?)format.Descendants(Main + element).Single().Attribute("val")));
            Assert.Equal("none", (string?)format.Descendants(Main + "left").Single().Attribute("style"));
            Assert.Equal(new[] { false, true }, Part(result.Document, "xl/worksheets/sheet1.xml").Descendants(Main + "cfRule")
                .OrderBy(rule => (string?)rule.Element(Main + "formula")).Select(rule => rule.Attribute("dxfId") == null));
        }

        [Fact]
        public void RulesThatAreLeftOutTakeNoPaletteColors() {
            string rules = string.Concat(Enumerable.Range(0, 56).Select(index =>
                $"<cfRule type=\"cellIs\" dxfId=\"{index}\" priority=\"{index + 1}\" operator=\"equal\"><formula>{index}</formula></cfRule>"));
            byte[] xls = SaveAsXls(
                sheet: "<sheetData><row r=\"1\"><c r=\"A1\" s=\"0\"><v>1</v></c></row></sheetData><conditionalFormatting sqref=\"A1:A9\">" + rules
                    + "<cfRule type=\"colorScale\" priority=\"99\"><colorScale><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"FFFF0000\"/><color rgb=\"FF00FF00\"/></colorScale></cfRule></conditionalFormatting>",
                styles: """
                    <fonts count="1"><font><sz val="11"/><color rgb="FF123456"/><name val="Calibri"/></font></fonts>
                    <fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>
                    <cellXfs count="1"><xf fontId="0" applyFont="1"/></cellXfs><dxfs count="56">
                    """ + string.Concat(Enumerable.Range(0, 56).Select(index => $"<dxf><font><color rgb=\"FF{index + 1:X2}4455\"/></font></dxf>")) + "</dxfs>",
                loss: OfficeLossPolicy.Report);

            using LegacyXlsLoadResult result = Reopen(xls);
            Assert.Contains(Part(result.Document, "xl/styles.xml").Element(Main + "fonts")!.Descendants(Main + "color"), color => (string?)color.Attribute("rgb") == "FF123456");
        }

        [Theory]
        [InlineData("1", "LEN(A1)", true)]
        [InlineData("2", "SUM(A1)", true)]
        [InlineData("2", "IF(LEN(A1)>1,1,0)", false)]
        public void RefusesACompatibilityVersionThatChangesAFormula(string version, string formula, bool saves) {
            string workbook = $"""
                <extLst><ext uri="{"{D14903EA-33C4-47F7-8F05-3474C54BE107}"}"><v:version setVersion="{version}" xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion"/></ext></extLst>
                """;
            string sheet = $"<sheetData><row r=\"1\"><c r=\"B1\"><f>{new XText(formula)}</f><v>1</v></c></row></sheetData>";
            Exception? refusal = Record.Exception(() => SaveAsXls(sheet, workbook: workbook));
            if (saves) Assert.Null(refusal);
            else Assert.Contains("compatibility version", Assert.IsType<OfficeConversionException>(refusal).Message);
        }

        [Fact]
        public void KeepsAHiddenNameThatOnlyLooksLikeAFunction() {
            byte[] xls = SaveAsXls("<sheetData/>", workbook: "<definedNames><definedName name=\"_xlfn.Custom\" hidden=\"1\">#NAME?</definedName></definedNames>");

            using LegacyXlsLoadResult result = Reopen(xls);
            Assert.Equal("_xlfn.Custom", (string?)Assert.Single(Part(result.Document, "xl/workbook.xml").Descendants(Main + "definedName")).Attribute("name"));
        }

        [Fact]
        public void KeepsIndexedColorsTheWorkbookRedefines() {
            string palette = string.Concat(Enumerable.Range(0, 64).Select(index => $"<rgbColor rgb=\"{(index == 10 ? "FF12AB34" : "FF000000")}\"/>"));
            byte[] xls = SaveAsXls(
                sheet: "<sheetData><row r=\"1\"><c r=\"A1\" s=\"1\"><v>1</v></c></row></sheetData>",
                styles: $"""
                    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
                    <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill></fills>
                    <borders count="1"><border/></borders>
                    <cellXfs count="2"><xf/><xf fillId="2" applyFill="1"/></cellXfs>
                    <colors><indexedColors>{palette}</indexedColors></colors>
                    """);

            using LegacyXlsLoadResult result = Reopen(xls);
            LegacyXlsCell cell = Assert.Single(result.Workbook.Worksheets[0].Cells);
            Assert.True(result.Workbook.TryResolveColor(result.Workbook.CellFormats[cell.StyleIndex].FillForegroundColorIndex, out string? color));
            Assert.Equal("FF12AB34", color);
        }

        [Fact]
        public void SplitsPrinterSettingsLongerThanOneRecord() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("After the settings");
            using (var settings = new MemoryStream(Enumerable.Range(0, 13000).Select(value => (byte)value).ToArray())) {
                sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.PrinterSettings).Feed(settings);
            }

            using LegacyXlsLoadResult result = Reopen(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
            Assert.Contains(result.Workbook.Worksheets[0].MetadataRecords, record => record.Kind == LegacyXlsWorksheetMetadataKind.PrinterSettings);
            Assert.Equal("After the settings", result.Document.Sheets[0].Cell(1, 1).GetValue<string>());
        }

        private static byte[] SaveAsXls(string sheet, string properties = "", string workbook = "", string? styles = null, OfficeLossPolicy loss = OfficeLossPolicy.Fail) {
            using var package = new MemoryStream();
            using (var archive = new ZipArchive(package, ZipArchiveMode.Create, leaveOpen: true)) {
                void Add(string name, string content) {
                    using var writer = new StreamWriter(archive.CreateEntry(name).Open());
                    writer.Write(content);
                }

                const string types = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
                const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                const string packageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
                Add("[Content_Types].xml", $"""
                    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{types}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{types}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{types}styles+xml"/></Types>
                    """);
                Add("_rels/.rels", $"<Relationships xmlns=\"{packageRelationships}\"><Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                Add("xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"{packageRelationships}\"><Relationship Id=\"rId1\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{relationships}/styles\" Target=\"styles.xml\"/></Relationships>");
                Add("xl/workbook.xml", $"<workbook xmlns=\"{Main}\" xmlns:r=\"{relationships}\">{properties}<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets>{workbook}</workbook>");
                Add("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{Main}\">{sheet}</worksheet>");
                Add("xl/styles.xml", $"<styleSheet xmlns=\"{Main}\">{styles ?? "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"1\"><fill/></fills><borders count=\"1\"><border/></borders><cellXfs count=\"1\"><xf/></cellXfs>"}</styleSheet>");
            }

            package.Position = 0;
            using ExcelDocument document = ExcelDocument.Load(package);
            return document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = loss });
        }

        private static LegacyXlsLoadResult Reopen(byte[] xls) {
            LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(xls));
            result.EnsureNoImportErrors();
            Assert.False(result.HasUnsupportedFeatures, string.Join("; ", result.UnsupportedFeatures.Select(feature => feature.ToString())));
            return result;
        }

        private static XElement Part(ExcelDocument document, string name) {
            using var archive = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
            using Stream stream = archive.GetEntry(name)!.Open();
            return XDocument.Load(stream).Root!;
        }
    }
}
