using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static readonly ExcelSaveOptions RichXlsb = new() { Format = ExcelFileFormat.Xlsb };
        private static readonly byte[] OtherPng = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

        [Fact]
        public void XlsbRichValues_PicturesAndErrorsSurviveSavingAndConverting() {
            using ExcelDocument source = CreateEmptyArrayError();
            source["Data"].SetInCellImage(2, 2, TinyPng, altText: "Logo");
            source["Data"].SetInCellImage(3, 2, OtherPng, altText: "Badge");
            string[] expected = ShownPictures(source);
            Assert.Equal(2, expected.Length);

            byte[] saved = source.ToBytes(RichXlsb);
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(expected, ShownPictures(loaded));
            Assert.Equal(new[] { "Data!G1=#CALC!" }, ShownErrors(loaded));
            Assert.Equal(saved, loaded.ToBytes(RichXlsb));

            using ExcelDocument asXlsx = ExcelDocument.Load(new MemoryStream(loaded.ToBytes()));
            Assert.Equal(expected, ShownPictures(asXlsx));
            Assert.Equal(new[] { "Data!G1=#CALC!" }, ShownErrors(asXlsx));
            Assert.Empty(asXlsx.ValidateDocument());

            // An edit of other cells keeps the parts as they were, and moved cells take their pictures along.
            loaded["Data"].Cell(9, 1).SetValue("x");
            loaded["Data"].InsertRows(3);
            byte[] moved = loaded.ToBytes(RichXlsb);
            using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(moved));
            Assert.Equal(new[] { expected[0], expected[1].Replace("B3", "B4") }, ShownPictures(edited));
            Assert.Equal(new[] { "Data!G1=#CALC!" }, ShownErrors(edited));
            Assert.Equal(ReadParts(saved, "richData"), ReadParts(moved, "richData"));
        }

        [Theory]
        [InlineData("add")]
        [InlineData("replace")]
        [InlineData("remove")]
        [InlineData("remove all")]
        public void XlsbRichValues_PicturesOfALoadedFileCanChange(string change) {
            using ExcelDocument source = CreateEmptyArrayError();
            source["Data"].SetInCellImage(2, 2, TinyPng, altText: "Logo");
            source["Data"].SetInCellImage(3, 2, OtherPng, altText: "Badge");
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source.ToBytes(RichXlsb)));
            ExcelSheet sheet = loaded["Data"];
            if (change == "add") sheet.SetInCellImage(1, 1, OtherPng, altText: "New");
            else if (change == "replace") sheet.SetInCellImage(2, 2, OtherPng, altText: "Changed");
            else Assert.True(sheet.RemoveInCellImage(2, 2));
            if (change == "remove all") Assert.True(sheet.RemoveInCellImage(3, 2));
            string[] expected = ShownPictures(loaded);
            Assert.Equal(change switch { "add" => 3, "replace" => 2, "remove" => 1, _ => 0 }, expected.Length);

            byte[] saved = loaded.ToBytes(RichXlsb);

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(expected, ShownPictures(reloaded));
            Assert.Equal(new[] { "Data!G1=#CALC!" }, ShownErrors(reloaded));
            Assert.Equal(expected.Length, ReadParts(saved, ".png").Count);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void XlsbRichValues_APictureCanBeAddedToALoadedFileWithoutOne(bool hasError) {
            using ExcelDocument source = hasError ? CreateEmptyArrayError() : ExcelDocument.Create();
            if (!hasError) source.AddSheet("Data").Cell(1, 1).SetValue(1d);
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source.ToBytes(RichXlsb)));

            loaded["Data"].SetInCellImage(2, 2, TinyPng, altText: "Logo");

            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(RichXlsb)));
            Assert.Equal(ShownPictures(loaded), ShownPictures(reloaded));
            Assert.Single(ShownPictures(reloaded));
            Assert.Equal(hasError ? new[] { "Data!G1=#CALC!" } : Array.Empty<string>(), ShownErrors(reloaded));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void XlsbRichValues_PictureChangesAreReportedWhenOtherMetadataCannotBeWrittenAgain(bool inPictureBlock) {
            using ExcelDocument source = ExcelDocument.Create();
            source.AddSheet("Data").SetInCellImage(2, 2, TinyPng, altText: "Logo");
            // A second metadata type, named by the picture's own block or by a block of its own.
            byte[] file = EditPart(source.ToBytes(RichXlsb), "metadata.bin", content => {
                var records = OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordReader.ReadAll(new MemoryStream(content)).Select(record => (record.Type, record.Data)).ToList();
                int type = records.FindIndex(record => record.Type == 335);
                records.Insert(type + 1, (335, records[type].Data.Take(8).Concat(new byte[] { 5, 0, 0, 0 }).Concat(Encoding.Unicode.GetBytes("XLMDX")).ToArray()));
                Increase(334);
                byte[] other = { 2, 0, 0, 0, 0, 0, 0, 0 };
                int block = records.FindIndex(record => record.Type == 51);
                if (inPictureBlock) {
                    records[block] = (51, new byte[] { 2, 0, 0, 0 }.Concat(records[block].Data.Skip(4)).Concat(other).ToArray());
                } else {
                    records.Insert(block + 1, (51, new byte[] { 1, 0, 0, 0 }.Concat(other).ToArray()));
                    Increase(records[block - 1].Type);
                }
                using var output = new MemoryStream();
                foreach (var record in records) OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordWriter.Write(output, record.Type, record.Data);
                return output.ToArray();

                void Increase(int collection) => records.Single(record => record.Type == collection).Data[0]++;
            });
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(file));
            string[] original = ShownPictures(loaded);
            Assert.Single(original);
            loaded["Data"].Cell(9, 1).SetValue("x");
            byte[] edited = loaded.ToBytes(RichXlsb);
            Assert.Equal(ReadParts(file, "metadata.bin"), ReadParts(edited, "metadata.bin"));

            loaded["Data"].SetInCellImage(2, 2, OtherPng, altText: "Logo");

            var refused = Assert.Throws<OfficeConversionException>(() => loaded.ToBytes(RichXlsb));
            Assert.Contains("rich values", refused.Message, StringComparison.Ordinal);
            byte[] reported = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });
            Assert.Equal(ReadParts(file, "metadata.bin"), ReadParts(reported, "metadata.bin"));
            using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(reported));
            Assert.Equal(original, ShownPictures(reloaded));
        }

        [Fact]
        public void XlsbRichValues_LinkedDataKeepsItsPartsAndPlainValues() {
            byte[] xlsx = CreateLinkedData();
            using ExcelDocument source = ExcelDocument.Load(new MemoryStream(xlsx));

            byte[] saved = source.ToBytes(RichXlsb);
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(saved));
            // An edit writes the worksheet again.
            loaded["Data"].Cell(5, 1).SetValue("edited");
            using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(RichXlsb)));
            byte[] converted = edited.ToBytes();

            Assert.Equal(ReadParts(xlsx, "xl/richData/rd"), ReadParts(saved, "xl/richData/rd"));
            Assert.Equal(ReadParts(xlsx, "xl/richData/rd"), ReadParts(converted, "xl/richData/rd"));
            using ExcelDocument result = ExcelDocument.Load(new MemoryStream(converted));
            Assert.Equal("Contoso", result["Data"].Cell(1, 1).GetValue().Value);
            Assert.Equal(12.5d, result["Data"].Cell(2, 1).GetValue().Value);
            Assert.Equal(new uint?[] { 1U, 0U, null }, NamedRichValues(result));
            Assert.Empty(result.ValidateDocument());
        }

        // Both files are from Excel, which stores the number of a rich value in another record than its format documentation says.
        [Theory]
        [InlineData("pictures-in-cells.xlsb", 3, 0)]
        [InlineData("dynamic-array-error.xlsb", 0, 1)]
        public void XlsbRichValues_AreReadAndWrittenAsExcelDoes(string name, int pictureCount, int errorCount) {
            byte[] excel = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", name));
            using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(excel));
            string[] pictures = ShownPictures(loaded), errors = ShownErrors(loaded).ToArray();
            Assert.Equal((pictureCount, errorCount), (pictures.Length, errors.Length));

            // A new XLSB file, because the workbook comes from an .xlsx one.
            using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(loaded.ToBytes()));
            byte[] written = converted.ToBytes(RichXlsb);
            Assert.Equal(ReadParts(excel, "metadata.bin"), ReadParts(written, "metadata.bin"));
            using ExcelDocument result = ExcelDocument.Load(new MemoryStream(written));
            Assert.Equal(pictures, ShownPictures(result));
            Assert.Equal(errors, ShownErrors(result));

            // A change of the loaded file adds to Excel's own records.
            loaded.Sheets[0].SetInCellImage(9, 9, OtherPng, altText: "New");
            using ExcelDocument changed = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(RichXlsb)));
            Assert.Equal(ShownPictures(loaded), ShownPictures(changed));
            Assert.Equal(pictures.Length + 1, ShownPictures(changed).Length);
            Assert.Equal(errors, ShownErrors(changed));
        }

        /// <summary>The rich value each cell of the first worksheet names, in cell order.</summary>
        private static uint?[] NamedRichValues(ExcelDocument document) {
            uint?[] blocks = RichValueErrorLookup.ReadValueIndexes(ExcelPartRef.Workbook(document).FirstPartOfKind(ExcelPartKind.CellMetadata).Root);
            return ExcelWorksheetScan.Cells(document.Sheets[0].GetOrCreateSheetData())
                .Select(cell => cell.ValueMetadataIndex is uint index ? blocks[(int)index - 1] : null).ToArray();
        }

        private static string[] ShownPictures(ExcelDocument document) => document.Sheets.SelectMany(sheet => sheet.GetInCellImages()
            .Select(image => $"{sheet.Name}!{image.CellReference} {image.ContentType} {image.AltText} {Convert.ToBase64String(image.Bytes)}")).ToArray();

        private static Dictionary<string, string> ReadParts(byte[] file, string folder) {
            using var archive = new ZipArchive(new MemoryStream(file), ZipArchiveMode.Read);
            return archive.Entries.Where(entry => entry.FullName.IndexOf(folder, StringComparison.Ordinal) >= 0).ToDictionary(entry => entry.FullName, entry => {
                using var content = new MemoryStream();
                using Stream input = entry.Open();
                input.CopyTo(content);
                return Convert.ToBase64String(content.ToArray());
            });
        }

        // A text and a number with an entity each, one nested in the other, with an array, property bags and a web picture.
        private static byte[] CreateLinkedData() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Contoso");
            sheet.Cell(2, 1).SetValue(12.5d);
            const string rich = "xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\"";
            const string rich2 = "xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\"";
            const string relationships = "http://schemas.microsoft.com/office/2017/06/relationships/";
            const string r = "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
            var parts = new (string Name, string Type, string Content, string Xml)[] {
                ("metadata", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
                    "<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><metadataTypes count=\"1\"><metadataType name=\"XLRICHVALUE\" minSupportedVersion=\"120000\"/></metadataTypes>"
                    + "<futureMetadata name=\"XLRICHVALUE\" count=\"2\">" + Block(1) + Block(0) + "</futureMetadata>"
                    + "<valueMetadata count=\"2\"><bk><rc t=\"1\" v=\"0\"/></bk><bk><rc t=\"1\" v=\"1\"/></bk></valueMetadata></metadata>"),
                ("richData/rdrichvalue", relationships + "rdRichValue", "application/vnd.ms-excel.rdrichvalue+xml",
                    $"<rvData {rich} count=\"3\"><rv s=\"0\"><fb>12.5</fb><v>0</v><v>0</v></rv><rv s=\"1\"><v>Contoso</v><v>0</v><v>2</v><v>0</v></rv><rv s=\"2\"><v>0</v></rv></rvData>"),
                ("richData/rdrichvaluestructure", relationships + "rdRichValueStructure", "application/vnd.ms-excel.rdrichvaluestructure+xml",
                    $"<rvStructures {rich} count=\"3\"><s t=\"_formattednumber\"><k n=\"_Format\" t=\"spb\"/><k n=\"n\" t=\"i\"/></s><s t=\"_entity\"><k n=\"_DisplayString\" t=\"s\"/><k n=\"Price\" t=\"r\"/><k n=\"Logo\" t=\"r\"/><k n=\"History\" t=\"a\"/></s><s t=\"_webimage\"><k n=\"WebImageIdentifier\" t=\"i\"/></s></rvStructures>"),
                ("richData/rdarray", relationships + "rdArray", "application/vnd.ms-excel.rdarray+xml", $"<arrayData {rich2} count=\"1\"><a r=\"1\" c=\"2\"><v t=\"i\">1</v><v t=\"i\">2</v></a></arrayData>"),
                ("richData/rdsupportingpropertybag", relationships + "rdSupportingPropertyBag", "application/vnd.ms-excel.rdsupportingpropertybag+xml",
                    $"<supportingPropertyBags {rich2}><spbData count=\"1\"><spb s=\"0\"><v>1</v></spb></spbData></supportingPropertyBags>"),
                ("richData/rdsupportingpropertybagstructure", relationships + "rdSupportingPropertyBagStructure", "application/vnd.ms-excel.rdsupportingpropertybagstructure+xml",
                    $"<spbStructures {rich2} count=\"1\"><s><k n=\"_Self\" t=\"i\"/></s></spbStructures>"),
                ("richData/rdrichvaluewebimage", "http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage", "application/vnd.ms-excel.rdrichvaluewebimage+xml",
                    $"<webImagesSrd xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage\" {r}><webImageSrd><address r:id=\"rId1\"/></webImageSrd></webImagesSrd>")
            };
            byte[] file = EditPart(document.ToBytes(), "sheet1.xml", static (string xml) => xml.Replace("r=\"A1\"", "r=\"A1\" vm=\"1\"").Replace("r=\"A2\"", "r=\"A2\" vm=\"2\""));
            file = EditPart(file, "workbook.xml.rels", xml => xml.Replace("</Relationships>", string.Concat(parts.Select((part, index) =>
                $"<Relationship Id=\"rIdRich{index}\" Type=\"{part.Type}\" Target=\"{part.Name}.xml\"/>")) + "</Relationships>"));
            file = EditPart(file, "[Content_Types].xml", xml => xml.Replace("</Types>", string.Concat(parts.Select(part =>
                $"<Override PartName=\"/xl/{part.Name}.xml\" ContentType=\"{part.Content}\"/>")) + "</Types>"));
            using var package = new MemoryStream();
            package.Write(file, 0, file.Length);
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                foreach (var part in parts) Add(archive, "xl/" + part.Name + ".xml", part.Xml);
                Add(archive, "xl/richData/_rels/rdrichvaluewebimage.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/logo.png\" TargetMode=\"External\"/></Relationships>");
            }
            return package.ToArray();

            static string Block(int value) => "<bk><extLst><ext uri=\"{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}\"><xlrd:rvb xmlns:xlrd=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\" i=\"" + value + "\"/></ext></extLst></bk>";

            static void Add(ZipArchive archive, string name, string xml) {
                using Stream output = archive.CreateEntry(name).Open();
                byte[] content = Encoding.UTF8.GetBytes(xml);
                output.Write(content, 0, content.Length);
            }
        }
    }
}
