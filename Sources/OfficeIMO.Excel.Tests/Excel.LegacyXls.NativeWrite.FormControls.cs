using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelLegacyXlsShapes {
        private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private static string ControlSample(string extension) => Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "excel-form-controls." + extension);

        [Theory]
        [InlineData("xls", false)]
        [InlineData("xls", true)]
        [InlineData("xlsx", true)]
        public void FormControlsFromExcelKeepTheirStateAndCells(string extension, bool saveAsXls) {
            // Excel saved the same controls in every format, so its XLSX file says what each of them has to be.
            Control[] expected = Controls(File.ReadAllBytes(ControlSample("xlsx")));
            Assert.Equal(17, expected.Length);
            using ExcelDocument original = ExcelDocument.Load(ControlSample(extension));
            using ExcelDocument copy = ExcelDocument.Load(new MemoryStream(original.ToBytes()));
            using ExcelDocument? saved = saveAsXls ? SaveAsXls(extension == "xls" ? copy : original) : null;

            Control[] actual = Controls((saved ?? original).ToBytes());

            Assert.Equal(string.Join("\n", expected.Select(control => control.Description)), string.Join("\n", actual.Select(control => control.Description)));
            for (int index = 0; index < expected.Length; index++) {
                // XLS measures a place in fractions of its cell, which are smaller than two pixels.
                Assert.Equal(4, actual[index].Offsets.Length);
                Assert.All(expected[index].Offsets.Zip(actual[index].Offsets, (first, second) => Math.Abs(first - second)), difference => Assert.InRange(difference, 0L, 2L * 9525L));
            }
        }

        [Fact]
        public void FilterArrowsAreNotFormControls() {
            using ExcelDocument document = ExcelDocument.Load(Corpus("apache-poi-testdata", "templateExcelWithAutofilter.xls"));
            ExcelSheet sheet = document.Sheets[0];
            object? value = sheet.Cell(2, 1).GetValue().Value;

            sheet.InsertRows(2, 1);

            Assert.Equal(value, sheet.Cell(3, 1).GetValue().Value);
            using var archive = new ZipArchive(new MemoryStream(document.ToBytes()));
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.StartsWith("xl/ctrlProps/", StringComparison.Ordinal));
        }

        [Fact]
        public void EditingCellsLeavesTheRecordsOfFormControlsAsTheyAre() {
            using ExcelDocument document = ExcelDocument.Load(ControlSample("xls"));
            byte[] original = File.ReadAllBytes(ControlSample("xls"));
            document["Lists"].Cell(10, 1).Value("Changed");

            byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });

            List<byte[]> own = Objects(original);
            Assert.Equal(17, own.Count);
            Assert.Equal(own, Objects(saved));

            // An object record starts with the common object data, which is 18 bytes long.
            static List<byte[]> Objects(byte[] file) {
                var records = new List<byte[]>();
                for (int offset = 0; offset + 8 < file.Length; offset++) {
                    if (file[offset] != 0x5d || file[offset + 1] != 0 || file[offset + 4] != 0x15 || file[offset + 5] != 0 || file[offset + 6] != 0x12 || file[offset + 7] != 0) continue;
                    records.Add(file.AsSpan(offset, 4 + file[offset + 2] + (file[offset + 3] << 8)).ToArray());
                }
                return records;
            }
        }

        [Fact]
        public void EntriesColorsAndNotesStayWithFormControlsAndMacrosAreReported() {
            XNamespace v = "urn:schemas-microsoft-com:vml", x = "urn:schemas-microsoft-com:office:excel";
            using ExcelDocument source = ExcelDocument.Load(ControlSample("xlsx"));
            source.Sheets[0].SetLegacyComment(1, 1, "Kept", "Reviewer", visible: false);
            using ExcelDocument vml = EditPart(source, ".vml", root => {
                XElement Data(string name) => root.Elements(v + "shape").Single(shape => (string?)shape.Attribute("id") == name).Element(x + "ClientData")!;
                Data("RunButton").Add(new XElement(x + "FmlaMacro", "[0]!Run"));
                Data("CheckOff").Add(new XElement(x + "Accel", "71"), new XElement(x + "Locked", "False"));
            });
            using ExcelDocument list = EditPart(vml, "ctrlProp14.xml", state => {
                state.SetAttributeValue("fmlaRange", null);
                state.Add(new XElement(state.Name.Namespace + "itemLst", new[] { "Red", "Zielony \u0105", "Blue", "White" }.Select(entry => new XElement(state.Name.Namespace + "item", new XAttribute("val", entry)))));
            });
            using ExcelDocument document = EditDrawing(list, drawing => {
                XElement check = drawing.Descendants(Xdr + "sp").Single(shape => (string?)shape.Descendants(Xdr + "cNvPr").Single().Attribute("name") == "CheckMixed");
                check.Descendants(A + "noFill").First().ReplaceWith(new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "FFFF00"))));
            });

            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(document, messages);
            byte[] package = saved.ToBytes();

            Assert.Equal("Kept", Assert.Single(saved.Sheets[0].GetComments()).Text);
            Assert.Contains(messages, message => message.Contains("macros assigned to form controls", StringComparison.Ordinal));
            Assert.Equal(17, Controls(package).Length);
            Assert.Equal(new[] { "Red", "Zielony \u0105", "Blue", "White" }, Part(package, "ctrlProp14.xml").Descendants().Where(item => item.Name.LocalName == "item").Select(item => (string?)item.Attribute("val")));
            Assert.Equal("4, 1", string.Join(", ", ((string)Part(package, "ctrlProp14.xml").Attribute("multiSel")!).Split(',').Select(int.Parse).OrderByDescending(entry => entry)));
            XElement savedVml = Part(package, ".vml");
            XElement flag = savedVml.Elements(v + "shape").Single(shape => (string?)shape.Attribute("id") == "CheckOff").Element(x + "ClientData")!;
            Assert.Equal(("71", "False"), (flag.Element(x + "Accel")?.Value, flag.Element(x + "Locked")?.Value));
            Assert.Equal("#ffff00", ((string?)savedVml.Elements(v + "shape").Single(shape => (string?)shape.Attribute("id") == "CheckMixed").Attribute("fillcolor"))?.ToLowerInvariant());
        }

        [Fact]
        public void FormControlsHaveShapeNumbersThatExcelAccepts() {
            using ExcelDocument original = ExcelDocument.Load(ControlSample("xlsx"));
            original.Sheets[0].AddShape("H2:I4", new ExcelShapeOptions { Name = "Between" });
            using ExcelDocument source = EditDrawing(original, drawing => {
                XElement shape = drawing.Elements().Last();
                shape.Remove();
                drawing.Elements().First().AddAfterSelf(shape);
            });
            source.DuplicateSheet(source.Sheets[0], "Second");
            // The copy has the state of its controls in parts of its own.
            byte[] copied = source.ToBytes();
            string[][] states = new[] { "sheet1.xml", "sheet3.xml" }.Select(name => {
                XElement relationships = Part(copied, "worksheets/_rels/" + name + ".rels");
                return Part(copied, "worksheets/" + name).Descendants(Main + "control").Select(control => Path.GetFileName((string)relationships.Elements().Single(item => (string?)item.Attribute("Id") == (string?)control.Attribute(Relationships + "id")).Attribute("Target")!)).ToArray();
            }).ToArray();
            Assert.Equal(34, states.SelectMany(sheet => sheet).Distinct().Count());
            Assert.Equal(states[0].Select(name => Part(copied, "ctrlProps/" + name).ToString()), states[1].Select(name => Part(copied, "ctrlProps/" + name).ToString()));
            foreach (ExcelSheet sheet in source.Sheets) sheet.SetLegacyComment(1, 1, "Kept", "Reviewer", visible: false);

            using ExcelDocument loaded = SaveAsXls(source);
            byte[] package = loaded.ToBytes();

            int[][] numbers = new[] { "sheet1.xml", "sheet2.xml", "sheet3.xml" }.Take(loaded.Sheets.Count)
                .Select(name => Part(package, "worksheets/" + name).Descendants(Main + "control").Select(control => int.Parse((string)control.Attribute("shapeId")!)).ToArray())
                .Where(sheet => sheet.Length != 0).ToArray();
            Assert.Equal(new[] { 17, 17 }, numbers.Select(sheet => sheet.Length));
            // Excel refuses a workbook with a control below 1,025, and each drawing has blocks of 1,024 numbers of its own.
            Assert.All(numbers.SelectMany(sheet => sheet), number => Assert.InRange(number, 1025, int.MaxValue));
            Assert.Empty(numbers[0].Select(number => number / 1024).Intersect(numbers[1].Select(number => number / 1024)));
            string?[] ids = Part(package, "drawings/drawing1.xml").Descendants(Xdr + "cNvPr").Select(names => (string?)names.Attribute("id")).ToArray();
            Assert.Equal((18, 18), (ids.Length, ids.Distinct().Count()));
        }

        [Fact]
        public void ACopiedWorksheetHasOneShapeForEachFormControl() {
            using ExcelDocument original = ExcelDocument.Load(ControlSample("xlsx"));
            using ExcelDocument source = EditDrawing(original, drawing => {
                string button = (string)drawing.Descendants(Xdr + "cNvPr").First().Attribute("id")!;
                drawing.Add(XElement.Parse($@"<xdr:absoluteAnchor xmlns:xdr=""{Xdr}"" xmlns:a=""{A}""><xdr:pos x=""0"" y=""0""/><xdr:ext cx=""9525"" cy=""9525""/><xdr:cxnSp macro=""""><xdr:nvCxnSpPr><xdr:cNvPr id=""2"" name=""Line""/><xdr:cNvCxnSpPr><a:stCxn id=""{button}"" idx=""0""/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst=""line""><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:absoluteAnchor>"));
            });

            source.DuplicateSheet(source.Sheets[0], "Second");

            byte[] package = source.ToBytes();
            XNamespace v = "urn:schemas-microsoft-com:vml", office = "urn:schemas-microsoft-com:office:office";
            XElement relationships = Part(package, "worksheets/_rels/sheet3.xml.rels"), copy = Part(package, Related("/drawing"));
            // Excel takes a shape for the one of a control only when all four places have the same number.
            string[] numbers = Part(package, "worksheets/sheet3.xml").Descendants(Main + "control").Select(control => $"{(string)control.Attribute("name")!} {(string)control.Attribute("shapeId")!}").ToArray();
            Assert.Equal(17, numbers.Distinct().Count());
            XElement[] shapes = copy.Descendants(Xdr + "sp").ToArray();
            Assert.Equal(numbers, shapes.Select(shape => shape.Descendants(Xdr + "cNvPr").Single()).Select(names => $"{(string)names.Attribute("name")!} {(string)names.Attribute("id")!}"));
            Assert.Equal(numbers.Select(number => "_x0000_s" + number.Split(' ')[1]), shapes.Select(shape => (string?)shape.Descendants().Single(item => item.Name.LocalName == "compatExt").Attribute("spid")));
            Assert.Equal(numbers, Part(package, Related("/vmlDrawing")).Elements(v + "shape").Select(shape => $"{(string)shape.Attribute("id")!} {((string)shape.Attribute(office + "spid")!).Substring(8)}"));
            Assert.Equal(numbers[0].Split(' ')[1], (string?)copy.Descendants(A + "stCxn").Single().Attribute("id"));

            string Related(string type) => Path.GetFileName((string)relationships.Elements().Single(item => ((string)item.Attribute("Type")!).EndsWith(type, StringComparison.Ordinal)).Attribute("Target")!);
        }

        // Excel 2007 describes controls in the VML drawing alone.
        [Fact]
        public void ControlsThatOnlyVmlDescribesKeepTheirLinesAndReportWhatIsLost() {
            XNamespace v = "urn:schemas-microsoft-com:vml", x = "urn:schemas-microsoft-com:office:excel";
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data").Cell(1, 1).Value("A");
            document.Sheets[0].SetLegacyComment(1, 1, "Kept", "Reviewer", visible: false);
            using ExcelDocument source = EditPart(document, ".vml", vml => {
                XElement Shape(string name, string type, string anchor, params object[] content) =>
                    new XElement(v + "shape", new XAttribute("id", name), new XAttribute(XName.Get("spid", "urn:schemas-microsoft-com:office:office"), "_x0000_s" + (2000 + name.Length)), new XElement(x + "ClientData", new XAttribute("ObjectType", type), new XElement(x + "Anchor", anchor), content));
                XElement button = Shape("Two", "Button", "250, 0, 1, 0, 300, 0, 4, 0");
                button.AddFirst(new XElement(v + "textbox", new XElement("div", new XElement("font", "First line")), new XElement("div", new XElement("b", "Second"))));
                XElement check = Shape("Check", "Checkbox", "2, 0, 8, 0, 4, 0, 9, 0");
                check.Add(new XAttribute("fillcolor", "#ff0 [13]"), new XAttribute("strokecolor", "red"), new XAttribute("strokeweight", "1.5pt"));
                check.AddFirst(new XElement(v + "textbox", new XElement("div", new XElement("font", new XElement("u", new XElement("s", "Done"))))));
                vml.Add(button, check, Shape("Long", "List", "2, 0, 1, 0, 4, 0, 6, 0", new XElement(x + "ListItem", new string('a', 256))));
            });

            var messages = new List<string>();
            using ExcelDocument saved = SaveAsXls(source, messages);

            string report = string.Join(" ", messages);
            Assert.All(new[] { "several formats", "column IV", "more than 255 characters" }, part => Assert.Contains(part, report, StringComparison.Ordinal));
            XElement shape = Part(saved.ToBytes(), "drawings/drawing1.xml").Descendants(Xdr + "sp").Single(item => (string?)item.Descendants(Xdr + "cNvPr").Single().Attribute("name") == "Check");
            Assert.Equal(new[] { "FFFF00", "FF0000" }, shape.Element(Xdr + "spPr")!.Descendants(A + "srgbClr").Select(color => ((string)color.Attribute("val")!).ToUpperInvariant()));
            Assert.Equal("19050", (string?)shape.Descendants(A + "ln").Single().Attribute("w"));
            Assert.Equal(("sng", "sngStrike"), ((string?)shape.Descendants(A + "rPr").First().Attribute("u"), (string?)shape.Descendants(A + "rPr").First().Attribute("strike")));
            Assert.Equal(new[] { "First line", "Second" }, Part(saved.ToBytes(), ".vml").Elements(v + "shape").Single(shape => (string?)shape.Attribute("id") == "Two").Descendants("div").Select(line => line.Value.Trim()));
        }

        private sealed record Control(string Description, long[] Offsets);

        // What a control is, shows and uses, from its own part, its reference in the worksheet and its shape.
        private static Control[] Controls(byte[] package) {
            XElement sheet = Part(package, "worksheets/sheet1.xml"), relationships = Part(package, "worksheets/_rels/sheet1.xml.rels"), drawing = Part(package, "drawings/drawing1.xml"), vml = Part(package, ".vml");
            XNamespace v = "urn:schemas-microsoft-com:vml", office = "urn:schemas-microsoft-com:office:office", x = "urn:schemas-microsoft-com:office:excel";
            return sheet.Descendants(Main + "control").Select(control => {
                string target = (string)relationships.Elements().Single(item => (string?)item.Attribute("Id") == (string?)control.Attribute(Relationships + "id")).Attribute("Target")!;
                string id = "_x0000_s" + (string)control.Attribute("shapeId")!, name = (string)control.Attribute("name")!;
                // The width of the bar in a list depends on the display, and the order of selected entries says nothing.
                IEnumerable<string> state = Part(package, Path.GetFileName(target)).Attributes().Where(item => !item.IsNamespaceDeclaration && !(item.Name.LocalName == "dx"))
                    .Select(item => item.Name.LocalName + "=" + (item.Name.LocalName == "multiSel" ? string.Join(",", item.Value.Split(',').Select(int.Parse).OrderBy(entry => entry)) : item.Value.Replace("'", string.Empty))).OrderBy(item => item, StringComparer.Ordinal);
                XElement properties = control.Element(Main + "controlPr")!, anchor = properties.Element(Main + "anchor")!;
                XElement shape = drawing.Descendants(Xdr + "sp").Single(item => (string?)item.Descendants(Xdr + "cNvPr").Single().Attribute("name") == name);
                Assert.Equal(id, (string?)shape.Descendants().Single(item => item.Name.LocalName == "compatExt").Attribute("spid"));
                XElement old = vml.Elements(v + "shape").Single(item => (string?)item.Attribute(office + "spid") == id), data = old.Element(x + "ClientData")!;
                Assert.Equal(name, (string?)old.Attribute("id"));
                string oldState = string.Join(" ", new[] { "FmlaLink", "FmlaRange", "Checked", "Sel", "TextHAlign", "TextVAlign", "PrintObject" }.Select(item => data.Element(x + item)?.Value.Replace("'", string.Empty)));
                string text = string.Concat(shape.Descendants(A + "t").Select(item => item.Value));
                Assert.Equal(text, string.Join(" ", (old.Element(v + "textbox")?.Value ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)));
                bool isHidden = ((string?)old.Attribute("style") ?? string.Empty).Replace(" ", string.Empty).Contains("visibility:hidden");
                string cells = string.Join(",", anchor.Descendants().Where(item => item.Name.LocalName is "col" or "row").Select(item => item.Value));
                string font = string.Join(" ", shape.Descendants(A + "rPr").Select(run => $"{(string?)run.Attribute("sz")} {(string?)run.Element(A + "latin")?.Attribute("typeface")}"));
                string settings = string.Join(" ", new[] { "print", "locked", "autoFill", "autoLine" }.Select(item => (string?)properties.Attribute(item) ?? "1"));
                return new Control($"{name} {string.Join(" ", state)} | {settings} {(string?)anchor.Attribute("moveWithCells")}{(string?)anchor.Attribute("sizeWithCells")} {cells} hidden={isHidden} | {text} {font} | {oldState}",
                    anchor.Descendants().Where(item => item.Name.LocalName is "colOff" or "rowOff").Select(item => long.Parse(item.Value)).ToArray());
            }).ToArray();
        }

        private static XElement Part(byte[] package, string name) {
            using var archive = new ZipArchive(new MemoryStream(package));
            using Stream part = archive.Entries.Single(entry => entry.FullName.EndsWith(name, StringComparison.Ordinal)).Open();
            return XElement.Load(part);
        }
    }
}
