using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using A = DocumentFormat.OpenXml.Drawing;
using Dgm = DocumentFormat.OpenXml.Drawing.Diagrams;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_ExcelTemplate_ReopensGeneratedSheetWithOriginalPrintLineEndings(bool standardWriter) {
            const string header = "&CCover\r\nDetails";
            const string footer = "&LNotes\r\nPage &P";
            using var original = ExcelDocument.Create();
            original.AddSheet("Template").Cell("A1").Value("{{Name}}");
            // An SDK save writes a bare CR, which XML readers fold into LF, so the edit writes a marker that is then
            // replaced with a character reference in the saved part.
            const string carriageReturn = "__CR__";
            string sheetEntry = string.Empty;
            byte[] edited = SdkPackageSnapshot.Edit(original, package => {
                WorksheetPart part = GetWorksheetPartByName(package, "Template");
                sheetEntry = part.Uri.OriginalString.TrimStart('/');
                part.Worksheet.AddChild(new HeaderFooter(
                    new OddHeader(header.Replace("\r", carriageReturn)),
                    new OddFooter(footer.Replace("\r", carriageReturn))), throwOnError: true);
            });
            string sheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(edited, sheetEntry, ignoreCase: true)).Replace(carriageReturn, "&#xD;");
            using var document = ExcelDocument.Load(new MemoryStream(PackageEntries.Replace(edited, sheetEntry, Encoding.UTF8.GetBytes(sheetXml), ignoreCase: true)));

            IDictionary<string, object?>[] items = {
                new Dictionary<string, object?> { ["Name"] = "Source" },
                new Dictionary<string, object?> { ["Name"] = "Generated" }
            };
            Assert.Equal(2, document.ApplyTemplateSheets("Template", items, (_, index) => index == 0 ? "Template" : "Generated"));

            byte[] saved = document.ToBytes(new ExcelSaveOptions { FastPackageWriter = !standardWriter });
            using var reopened = ExcelDocument.Load(new MemoryStream(saved));
            ExcelSheet generated = reopened["Generated"];
            Assert.Equal("Generated", generated.Cell("A1").GetValue<string>());
            foreach (ExcelSheet sheet in new[] { generated, reopened["Template"] }) {
                HeaderFooter printText = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Elements<HeaderFooter>());
                Assert.Equal(header, printText.OddHeader!.Text);
                Assert.Equal(footer, printText.OddFooter!.Text);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_ReplacesTextMarkersAcrossWorkbook() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.Markers.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var invoice = document.AddSheet("Invoice");
                invoice.Cell(1, 1).Value("Invoice {{Invoice.Number}}").Bold().FillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).Color(global::OfficeIMO.OfficeColor.Parse("1F4E79"));
                invoice.Cell(2, 1).Value("Customer: {{Customer.Name}}");

                var summary = document.AddSheet("Summary");
                summary.Cell(1, 1).Value("Total: {{Total}}");

                int replacements = document.ApplyTemplate(new Dictionary<string, object?> {
                    ["Invoice.Number"] = "INV-001",
                    ["Customer.Name"] = "Adatum",
                    ["Total"] = 123.45
                }, System.Globalization.CultureInfo.InvariantCulture);

                Assert.Equal(3, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Equal("Invoice INV-001", document["Invoice"].Cell(1, 1).GetValue<string>());
                Assert.Equal("Customer: Adatum", document["Invoice"].Cell(2, 1).GetValue<string>());
                Assert.Equal("Total: 123.45", document["Summary"].Cell(1, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_CreateFromTemplatePreservesStylesAndThemeParts() {
            string templatePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.SourceTemplate.xlsx");
            string outputPath = Path.Combine(_directoryWithFiles, "ExcelTemplate.FromTemplate.xlsx");

            using (var document = ExcelDocument.Create(templatePath)) {
                var sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("{{Name}}").Bold().FillColor(global::OfficeIMO.OfficeColor.Parse("FFF2CC"));
                sheet.Cell(2, 1).Value("Footer");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d }) });
                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(200), Title = "Template Chart" });
                document.Save();
            }

            using (var document = ExcelDocument.CreateFromTemplate(templatePath, outputPath)) {
                int replacements = document.ApplyTemplate(new Dictionary<string, object?> {
                    ["Name"] = "Adatum"
                });

                Assert.Equal(1, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(outputPath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Template"];
                Assert.Equal("Adatum", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal("Footer", sheet.Cell(2, 1).GetValue<string>());

                var style = sheet.Cell(1, 1).GetStyle();
                Assert.True(style.Bold);
                Assert.Equal("FFFFF2CC", style.FillColorArgb);

                using (SpreadsheetDocument package = SpreadsheetDocument.Open(outputPath, false)) {
                    Assert.NotNull(package.WorkbookPart!.GetPartsOfType<ThemePart>().FirstOrDefault());
                }
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_CanThrowOnMissingMarker() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.MissingMarker.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("Hello {{Name}}");

                Assert.Throws<InvalidOperationException>(() =>
                    sheet.ApplyTemplate(new Dictionary<string, object?>(), throwOnMissing: true));

                Assert.Throws<InvalidOperationException>(() =>
                    sheet.ApplyTemplate(new Dictionary<string, object?>(), new ExcelTemplateOptions {
                        MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                    }));
            }
        }

        [Fact]
        public void Test_ExcelTemplate_MissingValuePolicyCanReplaceMarkersWithEmptyStrings() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.MissingValuePolicy.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("Hello {{Name}} {{OptionalSuffix}}");
                sheet.Cell(2, 1).Value("{{OptionalTotal}}");
                sheet.Cell(3, 1).Value("Still {{Unknown}}");

                int replacements = sheet.ApplyTemplate(new Dictionary<string, object?> {
                    ["Name"] = "Adatum"
                }, new ExcelTemplateOptions {
                    MissingValueBehavior = ExcelTemplateMissingValueBehavior.EmptyString
                });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Template"];
                Assert.Equal("Hello Adatum ", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal(string.Empty, sheet.Cell(2, 1).GetValue<string>());
                Assert.Equal("Still ", sheet.Cell(3, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_KeepsRichInlineStringsInEveryRepeatedRow() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Invoice");
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(2, 1).Value("{{Name}}");
            sheet.Cell(2, 2).RichText(new ExcelRichTextRun("Note") { Italic = true });

            int replacements = sheet.ApplyTemplateRows(2, new[] {
                new Dictionary<string, object?> { ["Name"] = "First" },
                new Dictionary<string, object?> { ["Name"] = "Second" }
            });

            Assert.Equal(2, replacements);
            using var bytes = new MemoryStream(document.ToBytes());
            using var reopened = ExcelDocument.Load(bytes);
            Assert.Empty(reopened.ValidateDocument());
            ExcelSheet saved = reopened["Invoice"];
            Assert.Equal("First", saved.Cell(2, 1).GetValue<string>());
            Assert.Equal("Second", saved.Cell(3, 1).GetValue<string>());
            for (int row = 2; row <= 3; row++) {
                ExcelRichTextRun run = Assert.Single(saved.Cell(row, 2).GetRichText());
                Assert.Equal("Note", run.Text);
                Assert.True(run.Italic);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsTemplateRowAndShiftsFollowingRows() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRows.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Item").Bold().FillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).Color(global::OfficeIMO.OfficeColor.Parse("1F4E79"));
                sheet.Cell(1, 2).Value("Amount").Bold().FillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).Color(global::OfficeIMO.OfficeColor.Parse("1F4E79"));
                sheet.Cell(2, 1).Value("{{Name}}");
                sheet.Cell(2, 2).Value("{{Amount:currency}}");
                sheet.Cell(3, 1).Value("Footer");

                int replacements = sheet.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting",
                        ["Amount"] = 1200m
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support",
                        ["Amount"] = 300m
                    }
                }, new ExcelTemplateOptions {
                    FormatProvider = System.Globalization.CultureInfo.GetCultureInfo("en-US"),
                    MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Invoice"];
                Assert.Equal("Consulting", sheet.Cell(2, 1).GetValue<string>());
                Assert.Equal(1200d, sheet.Cell(2, 2).GetValue<double>());
                Assert.Equal("Support", sheet.Cell(3, 1).GetValue<string>());
                Assert.Equal(300d, sheet.Cell(3, 2).GetValue<double>());
                Assert.Equal("Footer", sheet.Cell(4, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRejectsExpansionBeyondWorksheetLimit() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsBounds.xlsx");

            using var document = ExcelDocument.Create(filePath);
            var sheet = document.AddSheet("Invoice");
            sheet.Cell(ExcelA1.MaxRows, 1).Value("{{Name}}");

            ArgumentOutOfRangeException exception = Assert.Throws<ArgumentOutOfRangeException>(() =>
                sheet.ApplyTemplateRows(ExcelA1.MaxRows, new[] {
                    new Dictionary<string, object?> { ["Name"] = "One" },
                    new Dictionary<string, object?> { ["Name"] = "Two" }
                }));
            Assert.Equal("rowBindings", exception.ParamName);
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRebasesFormulasAndShiftedMerges() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsFormulas.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Item");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("Double");
                sheet.Cell(2, 1).Value("{{Name}}");
                sheet.Cell(2, 2).Value("{{Amount}}");
                sheet.Cell(2, 3).Formula("B2*2");
                sheet.Cell(3, 1).Value("Footer");
                sheet.Cell(3, 3).Formula("B3");
                sheet.Range("A3:B3").Merge();

                int replacements = sheet.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting",
                        ["Amount"] = 1200
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support",
                        ["Amount"] = 300
                    }
                });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                var merge = Assert.Single(wsPart.Worksheet.Descendants<MergeCell>());

                Assert.Equal("B2*2", cells["C2"].CellFormula!.Text);
                Assert.Equal("B3*2", cells["C3"].CellFormula!.Text);
                Assert.Equal("B4", cells["C4"].CellFormula!.Text);
                Assert.Equal("A4:B4", merge.Reference!.Value);
                Assert.DoesNotContain("{{", wsPart.Worksheet.OuterXml, StringComparison.Ordinal);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRebasesStationaryFormulasAndRowMetadata() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsStationaryFormulas.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 4).Formula("B4+$B$4");
                sheet.Cell(1, 5).Formula("'Invoice'!$B$4");
                sheet.Cell(2, 1).Value("Intro");
                sheet.Cell(3, 1).Value("{{Name}}");
                sheet.Cell(3, 2).Value("{{Amount}}");
                sheet.Cell(3, 3).Formula("B3*2");
                sheet.Cell(3, 4).Formula("B2+B3+\"A3\"");
                sheet.Cell(3, 6).Formula("$B$3+B3");
                sheet.Cell(4, 1).Value("Footer");
                sheet.Cell(4, 2).Value(25);
                sheet.Cell(4, 3).Formula("B4");
                sheet.Range("A2:A4").Merge();
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                Row templateRow = worksheetPart.Worksheet.Descendants<Row>().Single(row => row.RowIndex?.Value == 3U);
                templateRow.Height = 30D;
                templateRow.CustomHeight = true;
                templateRow.Hidden = true;
                templateRow.OutlineLevel = 1;
                worksheetPart.Worksheet.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document["Invoice"];
                int replacements = sheet.ApplyTemplateRows(3, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting",
                        ["Amount"] = 1200
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support",
                        ["Amount"] = 300
                    }
                });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = worksheetPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                var rows = worksheetPart.Worksheet.Descendants<Row>().ToDictionary(row => row.RowIndex!.Value);
                MergeCell merge = Assert.Single(worksheetPart.Worksheet.Descendants<MergeCell>());

                Assert.Equal("B5+$B$5", cells["D1"].CellFormula!.Text);
                Assert.Equal("'Invoice'!$B$5", cells["E1"].CellFormula!.Text);
                Assert.Equal("B3*2", cells["C3"].CellFormula!.Text);
                Assert.Equal("B4*2", cells["C4"].CellFormula!.Text);
                Assert.Equal("B3+B4+\"A3\"", cells["D4"].CellFormula!.Text);
                Assert.Equal("$B$3+B3", cells["F3"].CellFormula!.Text);
                Assert.Equal("$B$3+B4", cells["F4"].CellFormula!.Text);
                Assert.Equal("B5", cells["C5"].CellFormula!.Text);
                Assert.Equal("A2:A5", merge.Reference!.Value);
                Assert.True(rows[4U].Hidden!.Value);
                Assert.True(rows[4U].CustomHeight!.Value);
                Assert.Equal(30D, rows[4U].Height!.Value);
                Assert.Equal(1, rows[4U].OutlineLevel!.Value);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRebasesSparklinesBelowTemplate() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsSparklines.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Item");
                sheet.Cell(2, 1).Value("{{Name}}");
                sheet.Cell(3, 1).Value(1);
                sheet.Cell(3, 2).Value(2);
                sheet.Cell(3, 3).Value(3);
                sheet.AddSparklines("A3:C3", "D3");

                int replacements = sheet.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting"
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support"
                    }
                });

                Assert.Equal(2, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var worksheet = spreadsheet.WorkbookPart!.WorksheetParts.First().Worksheet;
                var sparkline = worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.Sparkline>().Single();

                Assert.Equal("'Invoice'!A4:C4", sparkline.Formula!.Text);
                Assert.Equal("D4", sparkline.ReferenceSequence!.Text);
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet).ToList());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRebasesChartsAndKeepsPageSetup() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsCharts.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Item");
                sheet.Cell(2, 1).Value("{{Name}}");
                sheet.Cell(4, 1).Value("Region");
                sheet.Cell(4, 2).Value("Amount");
                sheet.Cell(5, 1).Value("EU");
                sheet.Cell(5, 2).Value(10);
                sheet.Cell(6, 1).Value("US");
                sheet.Cell(6, 2).Value(20);
                sheet.PageSetup.FitToWidth = 1U; sheet.PageSetup.FitToHeight = 0U;
                sheet.AddChart(OfficeChartType.ColumnClustered, "A4:B6", new OfficeIMO.Excel.ExcelChartOptions { Row = 8, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), HasHeaders = true, Title = "Sales" });

                int replacements = sheet.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting"
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support"
                    }
                });

                Assert.Equal(2, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                Xdr.OneCellAnchor anchor = Assert.Single(worksheetPart.DrawingsPart!.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>());
                var formulas = worksheetPart.DrawingsPart.ChartParts.Single().ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>()
                    .Select(formula => formula.Text)
                    .ToArray();
                PageSetup setup = worksheetPart.Worksheet.GetFirstChild<PageSetup>()!;

                Assert.Equal("8", anchor.FromMarker!.RowId!.Text);
                Assert.Contains(formulas, formula => formula == "'Invoice'!$B$5");
                Assert.Contains(formulas, formula => formula == "'Invoice'!$A$6:$A$7");
                Assert.Contains(formulas, formula => formula == "'Invoice'!$B$6:$B$7");
                Assert.Equal(1U, setup.FitToWidth!.Value);
                Assert.Equal(0U, setup.FitToHeight!.Value);
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet).ToList());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRebasesCrossSheetRelativeFormulas() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsCrossSheetFormulas.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var invoice = document.AddSheet("Invoice");
                document.AddSheet("Inputs");
                invoice.Cell(2, 1).Value("{{Name}}");
                invoice.Cell(2, 2).Formula("'Inputs'!B2+'Inputs'!$C$2");

                invoice.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting"
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support"
                    }
                });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, "Invoice");
                var cells = worksheetPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);

                Assert.Equal("'Inputs'!B2+'Inputs'!$C$2", cells["B2"].CellFormula!.Text);
                Assert.Equal("'Inputs'!B3+'Inputs'!$C$2", cells["B3"].CellFormula!.Text);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_OptionalRowsCanBeIncludedAndBound() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.OptionalRowsIncluded.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("Discount");
                sheet.Cell(2, 2).Value("{{Discount:currency}}");
                sheet.Cell(3, 1).Value("Reason");
                sheet.Cell(3, 2).Value("{{Reason}}");
                sheet.Cell(4, 1).Value("Footer");

                int replacements = sheet.ApplyTemplateOptionalRows(2, 2, include: true, new {
                    Discount = 25m,
                    Reason = "Loyalty"
                }, new ExcelTemplateOptions {
                    FormatProvider = System.Globalization.CultureInfo.GetCultureInfo("en-US"),
                    MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                });

                Assert.Equal(2, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Invoice"];
                Assert.Equal("Header", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal("Discount", sheet.Cell(2, 1).GetValue<string>());
                Assert.Equal(25d, sheet.Cell(2, 2).GetValue<double>());
                Assert.Equal("Reason", sheet.Cell(3, 1).GetValue<string>());
                Assert.Equal("Loyalty", sheet.Cell(3, 2).GetValue<string>());
                Assert.Equal("Footer", sheet.Cell(4, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_OptionalRowsCanBeRemovedAndShiftFollowingRows() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.OptionalRowsRemoved.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("Optional {{Note}}");
                sheet.Cell(3, 1).Value("Optional {{Amount:currency}}");
                sheet.Cell(4, 1).Value("Footer");

                int replacements = sheet.RemoveTemplateOptionalRows(2, 2);

                Assert.Equal(0, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Invoice"];
                Assert.Equal("Header", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal("Footer", sheet.Cell(2, 1).GetValue<string>());
                Assert.Null(sheet.Cell(3, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RemovingOptionalRowsRebasesChartsAndKeepsPageSetup() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.OptionalRowsCharts.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("Optional {{Note}}");
                sheet.Cell(3, 1).Value("Optional detail");
                sheet.Cell(5, 1).Value("Region");
                sheet.Cell(5, 2).Value("Amount");
                sheet.Cell(6, 1).Value("EU");
                sheet.Cell(6, 2).Value(10);
                sheet.Cell(7, 1).Value("US");
                sheet.Cell(7, 2).Value(20);
                sheet.PageSetup.FitToWidth = 1U; sheet.PageSetup.FitToHeight = 0U;
                sheet.AddChart(OfficeChartType.ColumnClustered, "A5:B7", new OfficeIMO.Excel.ExcelChartOptions { Row = 9, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), HasHeaders = true, Title = "Sales" });

                int replacements = sheet.RemoveTemplateOptionalRows(2, 2);

                Assert.Equal(0, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                Xdr.OneCellAnchor anchor = Assert.Single(worksheetPart.DrawingsPart!.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>());
                var formulas = worksheetPart.DrawingsPart.ChartParts.Single().ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>()
                    .Select(formula => formula.Text)
                    .ToArray();
                PageSetup setup = worksheetPart.Worksheet.GetFirstChild<PageSetup>()!;

                Assert.Equal("6", anchor.FromMarker!.RowId!.Text);
                Assert.Contains(formulas, formula => formula == "'Invoice'!$B$3");
                Assert.Contains(formulas, formula => formula == "'Invoice'!$A$4:$A$5");
                Assert.Contains(formulas, formula => formula == "'Invoice'!$B$4:$B$5");
                Assert.Equal(1U, setup.FitToWidth!.Value);
                Assert.Equal(0U, setup.FitToHeight!.Value);
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet).ToList());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RemovingOptionalRowsRewritesMovedFormulas() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.OptionalRowsRemovedFormulas.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("Optional {{Note}}");
                sheet.Cell(3, 1).Value("Optional {{Amount}}");
                sheet.Cell(4, 1).Formula("B4");

                sheet.RemoveTemplateOptionalRows(2, 2);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cell = wsPart.Worksheet.Descendants<Cell>().Single(item => item.CellReference?.Value == "A2");

                Assert.Equal("B2", cell.CellFormula!.Text);
                Assert.DoesNotContain(wsPart.Worksheet.Descendants<Cell>(), item => item.CellReference?.Value == "A4");
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RemovingOptionalRowsRebasesStationaryFormulasAndBoundaryMerges() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.OptionalRowsRemovedStationaryFormulas.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(1, 4).Formula("A4+$A$4");
                sheet.Cell(1, 5).Formula("'Invoice'!$A$4");
                sheet.Cell(1, 6).Formula("$A$2");
                sheet.Cell(1, 7).Formula("IF(\"A4\"=\"A4\",A4,0)");
                sheet.Cell(1, 8).Formula("SUM(A2:A5)");
                sheet.Cell(1, 9).Formula("SUM(A1:A3)");
                sheet.Cell(1, 10).Formula("SUM(A3:A4)");
                sheet.Cell(2, 1).Value("Optional {{Note}}");
                sheet.Cell(3, 1).Value("Optional {{Amount}}");
                sheet.Cell(4, 1).Value("Footer");
                sheet.Range("B1:B4").Merge();
                sheet.Range("C2:C3").Merge();

                sheet.RemoveTemplateOptionalRows(2, 2);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = worksheetPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                MergeCell merge = Assert.Single(worksheetPart.Worksheet.Descendants<MergeCell>());

                Assert.Equal("A2+$A$2", cells["D1"].CellFormula!.Text);
                Assert.Equal("'Invoice'!$A$2", cells["E1"].CellFormula!.Text);
                Assert.Equal("#REF!", cells["F1"].CellFormula!.Text);
                Assert.Equal("IF(\"A4\"=\"A4\",A2,0)", cells["G1"].CellFormula!.Text);
                Assert.Equal("SUM(A2:A3)", cells["H1"].CellFormula!.Text);
                Assert.Equal("SUM(A1:A1)", cells["I1"].CellFormula!.Text);
                Assert.Equal("SUM(A2:A2)", cells["J1"].CellFormula!.Text);
                Assert.Equal("B1:B2", merge.Reference!.Value);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRemapsRowBoundMetadata() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsMetadata.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("{{Name}}");
                sheet.Cell(3, 1).Value("Footer");
                sheet.Cell(3, 2).Value("Choice");
                sheet.Cell(3, 3).Value(1);
                sheet.AddComment(3, 1, "Footer note");
                sheet.Cell(4, 1).Value("Trailing");
                sheet.AddComment(4, 1, "Trailing note");
                sheet.AddHyperlink(3, 1, new Uri("https://example.org"));
                sheet.Range("C3").ConditionalFormat().Formula("C3>0");
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var worksheet = worksheetPart.Worksheet;
                var validations = worksheet.GetFirstChild<DataValidations>() ?? worksheet.InsertAfter(new DataValidations(), worksheet.GetFirstChild<SheetData>());
                validations.Append(new DataValidation {
                    Type = DataValidationValues.List,
                    SequenceOfReferences = new ListValue<StringValue> { InnerText = "B3" }
                });
                validations.Count = 1U;
                worksheet.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document["Invoice"];
                sheet.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting"
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support"
                    }
                });
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var worksheet = worksheetPart.Worksheet;
                var comments = worksheetPart.WorksheetCommentsPart!.Comments!.CommentList!.Elements<Comment>()
                    .OrderBy(comment => comment.Reference!.Value)
                    .ToList();
                Hyperlink hyperlink = Assert.Single(worksheet.Elements<Hyperlinks>().Single().Elements<Hyperlink>());
                DataValidation validation = Assert.Single(worksheet.GetFirstChild<DataValidations>()!.Elements<DataValidation>());
                ConditionalFormatting conditional = Assert.Single(worksheet.Elements<ConditionalFormatting>());
                VmlDrawingPart vmlPart = Assert.Single(worksheetPart.VmlDrawingParts);
                XDocument vml = XDocument.Load(vmlPart.GetStream());
                XNamespace excelNamespace = "urn:schemas-microsoft-com:office:excel";
                string[] vmlCoordinates = vml.Root!.Descendants(excelNamespace + "ClientData")
                    .Select(clientData => string.Join(
                        ",",
                        clientData.Element(excelNamespace + "Row")?.Value.Trim(),
                        clientData.Element(excelNamespace + "Column")?.Value.Trim()))
                    .OrderBy(value => value, StringComparer.Ordinal)
                    .ToArray();

                Assert.Equal(new[] { "A4", "A5" }, comments.Select(comment => comment.Reference!.Value).ToArray());
                Assert.Equal(new[] { "3,0", "4,0" }, vmlCoordinates);
                Assert.Equal("A4", hyperlink.Reference!.Value);
                Assert.Equal("B4", validation.SequenceOfReferences!.InnerText);
                Assert.Equal("C4", conditional.SequenceOfReferences!.InnerText);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingRowsRebasesNamedRangesAndTables() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingRowsNamedRangesTables.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("{{Name}}");
                sheet.Cell(4, 1).Value("Code");
                sheet.Cell(4, 2).Value("Amount");
                sheet.Cell(5, 1).Value("A");
                sheet.Cell(5, 2).Value(10);
                sheet.AddTable("A4:B5", hasHeaderRow: true, name: "SalesTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                document.SetNamedRange("GlobalSales", "'Invoice'!A4:B5", save: false);
                sheet.SetNamedRange("LocalSales", "A4:B5", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document["Invoice"];
                int replacements = sheet.ApplyTemplateRows(2, new[] {
                    new Dictionary<string, object?> {
                        ["Name"] = "Consulting"
                    },
                    new Dictionary<string, object?> {
                        ["Name"] = "Support"
                    }
                });

                Assert.Equal(2, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Invoice"];
                Assert.Equal("'Invoice'!$A$5:$B$6", document.GetNamedRangeText("GlobalSales"));
                Assert.Equal("$A$5:$B$6", sheet.GetNamedRangeText("LocalSales"));
                Assert.Empty(document.ValidateDocument());
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, "Invoice");
                TableDefinitionPart tablePart = Assert.Single(worksheetPart.TableDefinitionParts);
                Assert.Equal("A5:B6", tablePart.Table.Reference!.Value);
                Assert.Equal("A5:B6", tablePart.Table.GetFirstChild<AutoFilter>()!.Reference!.Value);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingTheLastRowOfATableGrowsTheTable() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingTableRow.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Budget");
                sheet.Cell(1, 1).Formula("SUM(Budget[Left])");
                sheet.Cell(3, 1).Value("Planned");
                sheet.Cell(3, 2).Value("Actual");
                sheet.Cell(3, 3).Value("Left");
                sheet.Cell(4, 1).Value("{{Planned:number}}");
                sheet.Cell(4, 2).Value("{{Actual:number}}");
                sheet.AddTable("A3:C4", hasHeaderRow: true, name: "Budget", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2)
                    .CalculatedColumn("Left", "Budget[@Planned]-Budget[@Actual]");
                sheet.Cell(6, 1).Value("Below");

                sheet.ApplyTemplateRows(4, new[] {
                    new Dictionary<string, object?> { ["Planned"] = 100, ["Actual"] = 60 },
                    new Dictionary<string, object?> { ["Planned"] = 50, ["Actual"] = 55 },
                    new Dictionary<string, object?> { ["Planned"] = 20, ["Actual"] = 0 }
                });
                document.Calculate();
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document["Budget"];
                Assert.Equal("A3:C6", sheet.GetTableRange("Budget"));
                Assert.Equal(55d, sheet.Cell(1, 1).GetValue<double>());
                Assert.Equal(-5d, sheet.Cell(5, 3).GetValue<double>());
                Assert.Equal("Below", sheet.Cell(8, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatingTableRowKeepsRecordsWhenOnlyTheTotalsFlagIsSet() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingTableRowTotalsFlag.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Budget");
                sheet.Cell(3, 1).Value("Item");
                sheet.Cell(4, 1).Value("{{Item}}");
                sheet.AddTable("A3:A4", hasHeaderRow: true, name: "Budget", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                Table table = spreadsheet.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single().Table;
                table.TotalsRowShown = true;
                table.TotalsRowCount = 0U;
                table.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document["Budget"];
                sheet.ApplyTemplateRows(4, new[] { "First", "Second", "Third" }
                    .Select(item => new Dictionary<string, object?> { ["Item"] = item }));

                Assert.Equal("A3:A6", sheet.GetTableRange("Budget"));
                Assert.Equal(new[] { "First", "Second", "Third" },
                    Enumerable.Range(4, 3).Select(row => sheet.Cell(row, 1).GetValue<string>()));
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RemovingOptionalRowsRebasesNamedRangesAndTables() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.OptionalRowsNamedRangesTables.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Header");
                sheet.Cell(2, 1).Value("Optional {{Note}}");
                sheet.Cell(3, 1).Value("Optional detail");
                sheet.Cell(5, 1).Value("Code");
                sheet.Cell(5, 2).Value("Amount");
                sheet.Cell(6, 1).Value("A");
                sheet.Cell(6, 2).Value(10);
                sheet.AddTable("A5:B6", hasHeaderRow: true, name: "SalesTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                document.SetNamedRange("GlobalSales", "'Invoice'!A5:B6", save: false);
                sheet.SetNamedRange("LocalSales", "A5:B6", save: false);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                var sheet = document["Invoice"];
                int replacements = sheet.RemoveTemplateOptionalRows(2, 2);

                Assert.Equal(0, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Invoice"];
                Assert.Equal("'Invoice'!$A$3:$B$4", document.GetNamedRangeText("GlobalSales"));
                Assert.Equal("$A$3:$B$4", sheet.GetNamedRangeText("LocalSales"));
                Assert.Empty(document.ValidateDocument());
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart worksheetPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, "Invoice");
                TableDefinitionPart tablePart = Assert.Single(worksheetPart.TableDefinitionParts);
                Assert.Equal("A3:B4", tablePart.Table.Reference!.Value);
                Assert.Equal("A3:B4", tablePart.Table.GetFirstChild<AutoFilter>()!.Reference!.Value);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsTemplateSheetForModels() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingSheets.xlsx");
            byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");

            using (var seed = ExcelDocument.Create()) {
                var seedSheet = seed.AddSheet("Region Template");
                seedSheet.Cell(1, 1).Value("Region {{Region}}").Bold().FillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).Color(global::OfficeIMO.OfficeColor.Parse("1F4E79"));
                seedSheet.Cell(2, 1).Value("Owner");
                seedSheet.Cell(2, 2).Value("{{Owner}}");
                seedSheet.Cell(3, 1).Value("Amount");
                seedSheet.Cell(3, 2).Value("{{Amount:currency}}");
                seedSheet.Range("B3").Validation().Decimal(ExcelDataValidationOperator.Between, 0, 1000, allowBlank: false, errorTitle: "Amount", errorMessage: "Use amount 0-1000");
                seedSheet.Range("C3").Validation().CustomFormula("'Region Template'!B3>0", allowBlank: false, errorTitle: "Amount", errorMessage: "Use positive amount");
                seedSheet.Range("B3").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "'Region Template'!B3");
                seedSheet.Cell(4, 2).Formula("'Region Template'!B3*2");
                seedSheet.Cell(5, 2).Formula("SUM(TemplateWorkbookArea)");
                seedSheet.Range("A1:B1").Merge();
                seedSheet.ColumnWidth(1, ExcelColumnWidth.Characters(18));
                seedSheet.PageSetup.FitToWidth = 1U; seedSheet.PageSetup.FitToHeight = 0U;
                seed.SetNamedRange("TemplateWorkbookArea", "'Region Template'!A1:B3", save: false);
                seedSheet.SetNamedRange("TemplateArea", "A1:B3", save: false);
                seedSheet.PageSetup.PrintArea = "A1:B7";
                seedSheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
                seedSheet.Cell(6, 1).Value("Owner");
                seedSheet.Cell(6, 2).Value("Amount");
                seedSheet.Cell(7, 1).Value("{{Owner}}");
                seedSheet.Cell(7, 2).Value("{{Amount}}");
                seedSheet.AddTable("A6:B7", hasHeaderRow: true, name: "RegionTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                using var document = SdkPackageSnapshot.EditAndLoad(seed, package => {
                    Table sourceTable = Assert.Single(GetWorksheetPartByName(package, "Region Template").TableDefinitionParts).Table!;
                    TableColumn amountColumn = sourceTable.TableColumns!.Elements<TableColumn>().Last();
                    amountColumn.CalculatedColumnFormula = new CalculatedColumnFormula("SUM(TemplateWorkbookArea)");
                    amountColumn.TotalsRowFunction = TotalsRowFunctionValues.Custom;
                    amountColumn.TotalsRowFormula = new TotalsRowFormula("SUM(TemplateWorkbookArea)");
                    sourceTable.Save();
                });
                var sheet = document["Region Template"];
                sheet.AddHyperlink("A9", new Uri("https://example.com/help"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "Help" });
                sheet.SetInternalLink(11, 1, "'Region Template'!A1", "Back to top");
                sheet.AddComment("A10", "Template note", author: "Template");
                sheet.AddImage(10, 3, png, new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = "image/png",
                    Width = OfficeIMO.OfficeLength.Pixels(18),
                    Height = OfficeIMO.OfficeLength.Pixels(14),
                    Name = "Static Logo",
                    AltText = "Static template logo"
                });
                var chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A6:B7", new OfficeIMO.Excel.ExcelChartOptions { Row = 12, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), HasHeaders = true, Title = "Regional total" });
                chart.ApplyStylePreset(ExcelChartStylePreset.Default);

                int replacements = document.ApplyTemplateSheets(
                    "Region Template",
                    new[] {
                        new RegionSheetTemplateModel {
                            Region = "North",
                            Owner = "Alice",
                            Amount = 125m
                        },
                        new RegionSheetTemplateModel {
                            Region = "South",
                            Owner = "Bob",
                            Amount = 250m
                        }
                    },
                    (model, index) => model.Region,
                    new ExcelTemplateOptions {
                        FormatProvider = System.Globalization.CultureInfo.GetCultureInfo("en-US"),
                        MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                    });

                Assert.Equal(10, replacements);
                document.Save(filePath);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Contains(document.Sheets, sheet => sheet.Name == "North");
                Assert.Contains(document.Sheets, sheet => sheet.Name == "South");

                var north = document["North"];
                var south = document["South"];
                Assert.Equal("Region North", north.Cell(1, 1).GetValue<string>());
                Assert.Equal("Alice", north.Cell(2, 2).GetValue<string>());
                Assert.Equal(125d, north.Cell(3, 2).GetValue<double>());
                Assert.Equal("Alice", north.Cell(7, 1).GetValue<string>());
                Assert.Equal("$A$1:$B$3", north.GetNamedRangeText("TemplateArea"));
                Assert.Equal("Region South", south.Cell(1, 1).GetValue<string>());
                Assert.Equal("Bob", south.Cell(2, 2).GetValue<string>());
                Assert.Equal(250d, south.Cell(3, 2).GetValue<double>());
                Assert.Equal("Bob", south.Cell(7, 1).GetValue<string>());
                Assert.Equal("$A$1:$B$3", south.GetNamedRangeText("TemplateArea"));
                Assert.Empty(document.ValidateDocument());
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart northPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, "North");
                WorksheetPart southPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, "South");

                foreach (var generatedSheet in new[] { new { Name = "North", Part = northPart }, new { Name = "South", Part = southPart } }) {
                    WorksheetPart worksheetPart = generatedSheet.Part;
                    var cells = worksheetPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                    MergeCell merge = Assert.Single(worksheetPart.Worksheet.Descendants<MergeCell>());
                    PageSetup setup = worksheetPart.Worksheet.GetFirstChild<PageSetup>()!;
                    var validations = worksheetPart.Worksheet.GetFirstChild<DataValidations>()!.Elements<DataValidation>().ToArray();
                    DataValidation validation = Assert.Single(validations, item => item.Type?.Value == DataValidationValues.Decimal);
                    DataValidation customValidation = Assert.Single(validations, item => item.Type?.Value == DataValidationValues.Custom);
                    ConditionalFormatting conditionalFormatting = Assert.Single(worksheetPart.Worksheet.Elements<ConditionalFormatting>());
                    ConditionalFormattingRule conditionalRule = Assert.Single(conditionalFormatting.Elements<ConditionalFormattingRule>());
                    TableParts tableParts = worksheetPart.Worksheet.GetFirstChild<TableParts>()!;
                    TableDefinitionPart tablePart = Assert.Single(worksheetPart.TableDefinitionParts);
                    var hyperlinks = worksheetPart.Worksheet.Descendants<Hyperlink>().ToArray();
                    Hyperlink hyperlink = Assert.Single(hyperlinks, item => item.Id != null);
                    Hyperlink internalHyperlink = Assert.Single(hyperlinks, item => item.Location != null);
                    HyperlinkRelationship hyperlinkRelationship = Assert.Single(worksheetPart.HyperlinkRelationships);
                    Comment comment = Assert.Single(worksheetPart.WorksheetCommentsPart!.Comments!.CommentList!.Elements<Comment>());
                    LegacyDrawing legacyDrawing = Assert.Single(worksheetPart.Worksheet.Descendants<LegacyDrawing>());
                    VmlDrawingPart vmlDrawingPart = Assert.Single(worksheetPart.VmlDrawingParts);
                    DocumentFormat.OpenXml.Spreadsheet.Drawing drawing = Assert.Single(worksheetPart.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Drawing>());
                    DrawingsPart drawingsPart = worksheetPart.DrawingsPart!;
                    Workbook workbook = spreadsheet.WorkbookPart!.Workbook;
                    ushort localSheetId = (ushort)workbook.Sheets!.Elements<Sheet>()
                        .Select((sheet, index) => new { Sheet = sheet, Index = index })
                        .Single(item => string.Equals(item.Sheet.Name?.Value, generatedSheet.Name, StringComparison.Ordinal))
                        .Index;
                    var localDefinedNames = workbook.DefinedNames!.Elements<DefinedName>()
                        .Where(name => name.LocalSheetId != null && name.LocalSheetId.Value == localSheetId)
                        .ToArray();
                    var workbookDefinedNames = workbook.DefinedNames!.Elements<DefinedName>()
                        .Where(name => name.LocalSheetId == null)
                        .ToArray();
                    ChartPart chartPart = Assert.Single(drawingsPart.ChartParts);
                    ChartStylePart chartStylePart = Assert.Single(chartPart.GetPartsOfType<ChartStylePart>());
                    ChartColorStylePart chartColorStylePart = Assert.Single(chartPart.GetPartsOfType<ChartColorStylePart>());
                    DocumentFormat.OpenXml.Drawing.Charts.ChartReference chartReference =
                        Assert.Single(drawingsPart.WorksheetDrawing!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.ChartReference>());
                    Xdr.Picture picture = Assert.Single(drawingsPart.WorksheetDrawing.Descendants<Xdr.Picture>());
                    DocumentFormat.OpenXml.Drawing.Blip blip = Assert.Single(picture.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
                    ImagePart imagePart = Assert.Single(drawingsPart.ImageParts);
                    var chartFormulas = chartPart.ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>()
                        .Select(formula => formula.Text)
                        .ToArray();

                    Assert.Equal($"'{generatedSheet.Name}'!B3*2", cells["B4"].CellFormula!.Text);
                    string workbookDefinedName = generatedSheet.Name == "North" ? "TemplateWorkbookArea" : $"TemplateWorkbookArea_{generatedSheet.Name}";
                    Assert.Equal($"SUM({workbookDefinedName})", cells["B5"].CellFormula!.Text);
                    TableColumn amountColumn = tablePart.Table.TableColumns!.Elements<TableColumn>().Last();
                    Assert.Equal($"SUM({workbookDefinedName})", amountColumn.CalculatedColumnFormula!.Text);
                    Assert.Equal($"SUM({workbookDefinedName})", amountColumn.TotalsRowFormula!.Text);
                    Assert.Equal("A1:B1", merge.Reference!.Value);
                    Assert.Equal(1U, setup.FitToWidth!.Value);
                    Assert.Equal(0U, setup.FitToHeight!.Value);
                    Assert.Equal("B3", validation.SequenceOfReferences!.InnerText);
                    Assert.Equal(DataValidationValues.Decimal, validation.Type!.Value);
                    Assert.Equal(DataValidationOperatorValues.Between, validation.Operator!.Value);
                    Assert.False(validation.AllowBlank!.Value);
                    Assert.Equal("0", validation.Formula1!.Text);
                    Assert.Equal("1000", validation.Formula2!.Text);
                    Assert.Equal("C3", customValidation.SequenceOfReferences!.InnerText);
                    Assert.False(customValidation.AllowBlank!.Value);
                    Assert.Equal($"'{generatedSheet.Name}'!B3>0", customValidation.Formula1!.Text);
                    Assert.Equal("B3", conditionalFormatting.SequenceOfReferences!.InnerText);
                    Assert.Equal(ConditionalFormatValues.CellIs, conditionalRule.Type!.Value);
                    Assert.Equal(ConditionalFormattingOperatorValues.GreaterThan, conditionalRule.Operator!.Value);
                    Assert.Equal($"'{generatedSheet.Name}'!B3", Assert.Single(conditionalRule.Elements<Formula>()).Text);
                    Assert.Contains(localDefinedNames, name => name.Name == "TemplateArea" && name.Text == $"'{generatedSheet.Name}'!$A$1:$B$3");
                    Assert.Contains(localDefinedNames, name => name.Name == "_xlnm.Print_Area" && name.Text == $"'{generatedSheet.Name}'!$A$1:$B$7");
                    Assert.Contains(localDefinedNames, name => name.Name == "_xlnm.Print_Titles" && name.Text == $"'{generatedSheet.Name}'!$1:$1");
                    Assert.Contains(workbookDefinedNames, name => name.Name == workbookDefinedName && name.Text == $"'{generatedSheet.Name}'!$A$1:$B$3");
                    Assert.Equal("A6:B7", tablePart.Table.Reference!.Value);
                    Assert.Equal("A6:B7", tablePart.Table.GetFirstChild<AutoFilter>()!.Reference!.Value);
                    Assert.Equal(1U, tableParts.Count!.Value);
                    Assert.Equal("A9", hyperlink.Reference!.Value);
                    Assert.Equal(hyperlinkRelationship.Id, hyperlink.Id!.Value);
                    Assert.Equal("https://example.com/help", hyperlinkRelationship.Uri.ToString());
                    Assert.Equal("A11", internalHyperlink.Reference!.Value);
                    Assert.Equal($"'{generatedSheet.Name}'!A1", internalHyperlink.Location!.Value);
                    Assert.Equal("A10", comment.Reference!.Value);
                    Assert.Equal("Template note", comment.InnerText);
                    Assert.Equal(worksheetPart.GetIdOfPart(vmlDrawingPart), legacyDrawing.Id!.Value);
                    Assert.Equal(worksheetPart.GetIdOfPart(drawingsPart), drawing.Id!.Value);
                    Assert.Equal(drawingsPart.GetIdOfPart(chartPart), chartReference.Id!.Value);
                    Assert.False(string.IsNullOrWhiteSpace(chartPart.GetIdOfPart(chartStylePart)));
                    Assert.False(string.IsNullOrWhiteSpace(chartPart.GetIdOfPart(chartColorStylePart)));
                    Assert.Equal(drawingsPart.GetIdOfPart(imagePart), blip.Embed!.Value);
                    Assert.Equal("Static Logo", picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Name);
                    Assert.Equal("Static template logo", picture.NonVisualPictureProperties.NonVisualDrawingProperties.Description);
                    Assert.Contains(chartFormulas, formula => formula == $"'{generatedSheet.Name}'!$B$6");
                    Assert.Contains(chartFormulas, formula => formula == $"'{generatedSheet.Name}'!$A$7:$A$7");
                    Assert.Contains(chartFormulas, formula => formula == $"'{generatedSheet.Name}'!$B$7:$B$7");
                    Assert.DoesNotContain(chartFormulas, formula => formula != null && formula.Contains("Region Template", StringComparison.Ordinal));
                    Assert.DoesNotContain("{{", worksheetPart.Worksheet.OuterXml, StringComparison.Ordinal);
                }

                string[] tableNames = spreadsheet.WorkbookPart!.WorksheetParts
                    .SelectMany(part => part.TableDefinitionParts)
                    .Select(part => part.Table!.Name!.Value!)
                    .OrderBy(name => name, StringComparer.Ordinal)
                    .ToArray();
                Assert.Equal(2, tableNames.Length);
                Assert.Equal(tableNames.Length, tableNames.Distinct(StringComparer.OrdinalIgnoreCase).Count());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsMaterializedSheetWithSavedMetadata() {
            using var output = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                ExcelSheet template = document.AddSheet("Template");
                template.Cell("A1").Value("{{Region}}");
                template.Range("A1:B1").Merge();
                template.ColumnWidth(1, ExcelColumnWidth.Characters(18));
                template.Range("A3").ConditionalFormat().Formula("A3>0");
                template.AddHyperlink("B3", new Uri("https://example.com/help"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "Help" });
                template.Cell("A4").Value("Name");
                template.Cell("A5").Value("Sample");
                template.AddTable("A4:A5", hasHeaderRow: true, name: "TemplateTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

                int replacements = document.ApplyTemplateSheets(
                    "Template", new[] { new { Region = "Template" }, new { Region = "North" } }, (model, _) => model.Region);
                Assert.Equal(2, replacements);
                document.Save(output);
            }

            output.Position = 0;
            using var reopened = SpreadsheetDocument.Open(output, false);
            WorksheetPart source = GetWorksheetPartByNameForTemplateTests(reopened, "Template");
            WorksheetPart generated = GetWorksheetPartByNameForTemplateTests(reopened, "North");
            Assert.Equal("A1:B1", Assert.Single(generated.Worksheet.Descendants<MergeCell>()).Reference!.Value);
            Assert.Equal(Assert.Single(source.Worksheet.Descendants<Column>()).Width!.Value,
                Assert.Single(generated.Worksheet.Descendants<Column>()).Width!.Value);
            Assert.Equal("A3>0", Assert.Single(generated.Worksheet.Elements<ConditionalFormatting>()
                .SelectMany(owner => owner.Descendants<Formula>())).Text);
            Assert.Equal("B3", Assert.Single(generated.Worksheet.Descendants<Hyperlink>()).Reference!.Value);
            TablePart table = Assert.Single(generated.Worksheet.Descendants<TablePart>());
            Assert.Equal("A4:A5", ((TableDefinitionPart)generated.GetPartById(table.Id!.Value!)).Table.Reference!.Value);
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsTemplateSheetPreservesChartEmbeddedPackageParts() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingSheets.ChartEmbeddedPackage.xlsx");
            byte[] embeddedBytes = { 0x50, 0x4B, 0x03, 0x04, 0x4F, 0x49, 0x4D, 0x4F };

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Chart Template");
                sheet.Cell(1, 1).Value("Region {{Region}}");
                sheet.Cell(3, 1).Value("Metric");
                sheet.Cell(3, 2).Value("Value");
                sheet.Cell(4, 1).Value("Sales");
                sheet.Cell(4, 2).Value("{{Amount}}");
                sheet.AddChart(OfficeChartType.ColumnClustered, "A3:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 6, Column = 3, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), HasHeaders = true, Title = "Regional total" });
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                ChartPart sourceChartPart = spreadsheet.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single();
                EmbeddedPackagePart sourceEmbeddedPackage = sourceChartPart.AddEmbeddedPackagePart(EmbeddedPackagePartType.Xlsx);
                using var stream = new MemoryStream(embeddedBytes);
                sourceEmbeddedPackage.FeedData(stream);
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                int replacements = document.ApplyTemplateSheets(
                    "Chart Template",
                    new[] {
                        new RegionSheetTemplateModel {
                            Region = "North",
                            Amount = 125m
                        },
                        new RegionSheetTemplateModel {
                            Region = "South",
                            Amount = 250m
                        }
                    },
                    (model, index) => model.Region,
                    new ExcelTemplateOptions {
                        MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                    });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                foreach (string sheetName in new[] { "North", "South" }) {
                    WorksheetPart worksheetPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, sheetName);
                    ChartPart chartPart = Assert.Single(worksheetPart.DrawingsPart!.ChartParts);
                    EmbeddedPackagePart embeddedPackagePart = Assert.Single(chartPart.GetPartsOfType<EmbeddedPackagePart>());
                    using Stream embeddedStream = embeddedPackagePart.GetStream(FileMode.Open, FileAccess.Read);
                    using var buffer = new MemoryStream();
                    embeddedStream.CopyTo(buffer);

                    Assert.Equal(embeddedBytes, buffer.ToArray());
                }
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsTemplateSheetPreservesChartDrawingParts() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingSheets.ChartDrawingPart.xlsx");
            byte[] imageBytes = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Chart Template");
                sheet.Cell(1, 1).Value("Region {{Region}}");
                sheet.Cell(3, 1).Value("Metric");
                sheet.Cell(3, 2).Value("Value");
                sheet.Cell(4, 1).Value("Sales");
                sheet.Cell(4, 2).Value("{{Amount}}");
                sheet.AddChart(OfficeChartType.ColumnClustered, "A3:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 6, Column = 3, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), HasHeaders = true, Title = "Regional total" });
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                ChartPart sourceChartPart = spreadsheet.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single();
                string chartDrawingRelationshipId = "rIdUserShapes";
                ChartDrawingPart sourceChartDrawingPart = sourceChartPart.AddNewPart<ChartDrawingPart>(chartDrawingRelationshipId);
                new DocumentFormat.OpenXml.Drawing.Charts.UserShapes().Save(sourceChartDrawingPart);
                ImagePart sourceImagePart = sourceChartDrawingPart.AddImagePart(ImagePartType.Png, "rIdImage1");
                using (var stream = new MemoryStream(imageBytes)) {
                    sourceImagePart.FeedData(stream);
                }

                sourceChartPart.ChartSpace!.AppendChild(new DocumentFormat.OpenXml.Drawing.Charts.UserShapesReference {
                    Id = chartDrawingRelationshipId
                });
                sourceChartPart.ChartSpace.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                int replacements = document.ApplyTemplateSheets(
                    "Chart Template",
                    new[] {
                        new RegionSheetTemplateModel {
                            Region = "North",
                            Amount = 125m
                        },
                        new RegionSheetTemplateModel {
                            Region = "South",
                            Amount = 250m
                        }
                    },
                    (model, index) => model.Region,
                    new ExcelTemplateOptions {
                        MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                    });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                foreach (string sheetName in new[] { "North", "South" }) {
                    WorksheetPart worksheetPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, sheetName);
                    ChartPart chartPart = Assert.Single(worksheetPart.DrawingsPart!.ChartParts);
                    DocumentFormat.OpenXml.Drawing.Charts.UserShapesReference userShapesReference =
                        Assert.Single(chartPart.ChartSpace!.Elements<DocumentFormat.OpenXml.Drawing.Charts.UserShapesReference>());
                    ChartDrawingPart chartDrawingPart = Assert.Single(chartPart.GetPartsOfType<ChartDrawingPart>());
                    ImagePart imagePart = Assert.Single(chartDrawingPart.ImageParts);

                    using Stream imageStream = imagePart.GetStream(FileMode.Open, FileAccess.Read);
                    using var buffer = new MemoryStream();
                    imageStream.CopyTo(buffer);

                    Assert.Equal(chartPart.GetIdOfPart(chartDrawingPart), userShapesReference.Id!.Value);
                    Assert.NotNull(chartDrawingPart.UserShapes);
                    Assert.Equal(imageBytes, buffer.ToArray());
                }
            }
        }

        [Fact]
        public void Test_ExcelTemplate_RepeatsTemplateSheetPreservesDiagramDrawingParts() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.RepeatingSheets.DiagramDrawingParts.xlsx");
            byte[] imageBytes = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");
            string dataXml = "<dgm:dataModel xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><dgm:ptLst /><dgm:cxnLst /><dgm:bg /><dgm:whole /></dgm:dataModel>";
            string layoutXml = "<dgm:layoutDef uniqueId=\"urn:officeimo:test:layout\" xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><dgm:title val=\"\" /><dgm:desc val=\"\" /><dgm:catLst><dgm:cat type=\"list\" pri=\"400\" /></dgm:catLst><dgm:layoutNode name=\"diagram\" /></dgm:layoutDef>";
            string colorsXml = "<dgm:colorsDef uniqueId=\"urn:officeimo:test:colors\" xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><dgm:title val=\"\" /><dgm:desc val=\"\" /><dgm:catLst><dgm:cat type=\"accent1\" pri=\"11200\" /></dgm:catLst></dgm:colorsDef>";
            string styleXml = "<dgm:styleDef uniqueId=\"urn:officeimo:test:style\" xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><dgm:title val=\"\" /><dgm:desc val=\"\" /><dgm:catLst><dgm:cat type=\"simple\" pri=\"10100\" /></dgm:catLst></dgm:styleDef>";

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Diagram Template");
                sheet.Cell(1, 1).Value("Region {{Region}}");
                sheet.Cell(3, 1).Value("Metric");
                sheet.Cell(3, 2).Value("Value");
                sheet.Cell(4, 1).Value("Sales");
                sheet.Cell(4, 2).Value("{{Amount}}");
                sheet.AddChart(OfficeChartType.ColumnClustered, "A3:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 6, Column = 3, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), HasHeaders = true, Title = "Regional total" });
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true)) {
                DrawingsPart drawingsPart = spreadsheet.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
                DiagramLayoutDefinitionPart layoutPart = drawingsPart.AddNewPart<DiagramLayoutDefinitionPart>("rIdDiagramLayout");
                DiagramColorsPart colorsPart = drawingsPart.AddNewPart<DiagramColorsPart>("rIdDiagramColors");
                DiagramStylePart stylePart = drawingsPart.AddNewPart<DiagramStylePart>("rIdDiagramStyle");
                DiagramDataPart dataPart = drawingsPart.AddNewPart<DiagramDataPart>("rIdDiagramData");
                FeedPart(layoutPart, layoutXml);
                FeedPart(colorsPart, colorsXml);
                FeedPart(stylePart, styleXml);
                FeedPart(dataPart, dataXml);
                ImagePart dataImagePart = dataPart.AddImagePart(ImagePartType.Png, "rIdDataImage");
                using (var stream = new MemoryStream(imageBytes)) {
                    dataImagePart.FeedData(stream);
                }

                drawingsPart.WorksheetDrawing!.Append(CreateDiagramAnchor(
                    drawingsPart.GetIdOfPart(layoutPart)!,
                    drawingsPart.GetIdOfPart(colorsPart)!,
                    drawingsPart.GetIdOfPart(stylePart)!,
                    drawingsPart.GetIdOfPart(dataPart)!));
                drawingsPart.WorksheetDrawing.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                int replacements = document.ApplyTemplateSheets(
                    "Diagram Template",
                    new[] {
                        new RegionSheetTemplateModel {
                            Region = "North",
                            Amount = 125m
                        },
                        new RegionSheetTemplateModel {
                            Region = "South",
                            Amount = 250m
                        }
                    },
                    (model, index) => model.Region,
                    new ExcelTemplateOptions {
                        MissingValueBehavior = ExcelTemplateMissingValueBehavior.Throw
                    });

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                foreach (string sheetName in new[] { "North", "South" }) {
                    WorksheetPart worksheetPart = GetWorksheetPartByNameForTemplateTests(spreadsheet, sheetName);
                    DrawingsPart drawingsPart = worksheetPart.DrawingsPart!;
                    Dgm.RelationshipIds relationships =
                        Assert.Single(drawingsPart.WorksheetDrawing!.Descendants<Dgm.RelationshipIds>());
                    DiagramLayoutDefinitionPart layoutPart = Assert.Single(drawingsPart.DiagramLayoutDefinitionParts);
                    DiagramColorsPart colorsPart = Assert.Single(drawingsPart.DiagramColorsParts);
                    DiagramStylePart stylePart = Assert.Single(drawingsPart.DiagramStyleParts);
                    DiagramDataPart dataPart = Assert.Single(drawingsPart.DiagramDataParts);
                    ImagePart dataImagePart = Assert.Single(dataPart.ImageParts);

                    using Stream imageStream = dataImagePart.GetStream(FileMode.Open, FileAccess.Read);
                    using var buffer = new MemoryStream();
                    imageStream.CopyTo(buffer);

                    Assert.Equal(drawingsPart.GetIdOfPart(layoutPart), relationships.LayoutPart);
                    Assert.Equal(drawingsPart.GetIdOfPart(colorsPart), relationships.ColorPart);
                    Assert.Equal(drawingsPart.GetIdOfPart(stylePart), relationships.StylePart);
                    Assert.Equal(drawingsPart.GetIdOfPart(dataPart), relationships.DataPart);
                    Assert.Equal(layoutXml, ReadPartText(layoutPart));
                    Assert.Equal(colorsXml, ReadPartText(colorsPart));
                    Assert.Equal(styleXml, ReadPartText(stylePart));
                    Assert.Equal(dataXml, ReadPartText(dataPart));
                    Assert.Equal(imageBytes, buffer.ToArray());
                }
            }
        }

        [Fact]
        public void Test_ExcelTemplate_ImageMarkersBindBytesAndStreams() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.ImageMarkers.xlsx");
            byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("{{Logo}}");
                sheet.Cell(3, 1).Value("{{Badge}}");

                using var badgeStream = new MemoryStream(png);
                int replacements = sheet.ApplyTemplate(new Dictionary<string, object?> {
                    ["Logo"] = ExcelTemplateImage.FromBytes(png, width: OfficeIMO.OfficeLength.Pixels(24), height: OfficeIMO.OfficeLength.Pixels(18), name: "Logo", altText: "Company logo"),
                    ["Badge"] = ExcelTemplateImage.FromStream(badgeStream, width: OfficeIMO.OfficeLength.Pixels(12), height: OfficeIMO.OfficeLength.Pixels(10), name: "Badge", altText: "Status badge")
                });

                Assert.Equal(2, replacements);
                Assert.Equal(2, sheet.Images.Count());
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var pictures = wsPart.DrawingsPart!.WorksheetDrawing!.Descendants<Xdr.Picture>().ToList();
                var extents = wsPart.DrawingsPart.WorksheetDrawing.Descendants<Xdr.Extent>().ToList();

                Assert.Equal(2, pictures.Count);
                Assert.Contains(pictures, picture => picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Name == "Logo");
                Assert.Contains(pictures, picture => picture.NonVisualPictureProperties!.NonVisualDrawingProperties!.Name == "Badge");
                Assert.Contains(extents, extent => extent.Cx!.Value == 24L * 9525L && extent.Cy!.Value == 18L * 9525L);
                Assert.Contains(extents, extent => extent.Cx!.Value == 12L * 9525L && extent.Cy!.Value == 10L * 9525L);
                Assert.DoesNotContain("{{", wsPart.Worksheet!.OuterXml, StringComparison.Ordinal);
                Assert.Equal(2, wsPart.DrawingsPart.ImageParts.Count());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_ImageFromBytesNormalizesKnownContentTypeAlias() {
            var image = ExcelTemplateImage.FromBytes(new byte[] { 0xFF, 0xD8, 0xFF, 0xD9 }, " image/jpg; charset=binary ");

            Assert.Equal(OfficeImageInfo.GetContentType(OfficeImageFormat.Jpeg), image.ContentType);
        }

        [Fact]
        public void Test_ExcelTemplate_BindsObjectModelAndFormatAliases() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.ObjectModel.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("Customer: {{Customer.Name}}");
                sheet.Cell(2, 1).Value("Total: {{Total:currency}}");
                sheet.Cell(3, 1).Value("Issued: {{Issued:yyyy-MM-dd}}");
                sheet.Cell(4, 1).Value("Completion: {{Completion:percent}}");

                int replacements = document.ApplyTemplate(new InvoiceTemplateModel {
                    Customer = new CustomerTemplateModel { Name = "Adatum" },
                    Total = 123.45m,
                    Issued = new DateTime(2026, 5, 21),
                    Completion = 0.5
                }, System.Globalization.CultureInfo.GetCultureInfo("en-US"));

                Assert.Equal(4, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Invoice"];
                Assert.Equal("Customer: Adatum", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal("Total: $123.45", sheet.Cell(2, 1).GetValue<string>());
                Assert.Equal("Issued: 2026-05-21", sheet.Cell(3, 1).GetValue<string>());
                Assert.Equal("Completion: 50.00%", sheet.Cell(4, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_OptionsSupportCustomFormatters() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.CustomFormatters.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("Customer {{Name:upper}}");
                sheet.Cell(2, 1).Value("Risk {{Score:risk}}");
                sheet.Cell(3, 1).Value("{{Nullable:fallback}}");

                var options = new ExcelTemplateOptions {
                    FormatProvider = System.Globalization.CultureInfo.InvariantCulture,
                    ThrowOnMissing = true
                }
                    .AddFormatter("upper", (value, provider) =>
                        Convert.ToString(value, provider as System.Globalization.CultureInfo ?? System.Globalization.CultureInfo.CurrentCulture)?.ToUpperInvariant() ?? string.Empty)
                    .AddFormatter("risk", (value, provider) =>
                        Convert.ToDouble(value, provider as System.Globalization.CultureInfo ?? System.Globalization.CultureInfo.CurrentCulture) >= 80 ? "High" : "Low")
                    .AddFormatter("fallback", (value, provider) =>
                        value == null ? "n/a" : Convert.ToString(value, provider as System.Globalization.CultureInfo ?? System.Globalization.CultureInfo.CurrentCulture) ?? string.Empty);

                int replacements = sheet.ApplyTemplate(new Dictionary<string, object?> {
                    ["Name"] = "Adatum",
                    ["Score"] = 87,
                    ["Nullable"] = null
                }, options);

                Assert.Equal(3, replacements);
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                var sheet = document["Template"];
                Assert.Equal("Customer ADATUM", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal("Risk High", sheet.Cell(2, 1).GetValue<string>());
                Assert.Equal("n/a", sheet.Cell(3, 1).GetValue<string>());
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_ExcelTemplate_WholeCellMarkersWriteTypedValuesAndNumberFormats() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.TypedMarkers.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Invoice");
                sheet.Cell(1, 1).Value("{{Total:currency}}");
                sheet.Cell(2, 1).Value("{{Completion:percent}}");
                sheet.Cell(3, 1).Value("{{Issued:date}}");

                int replacements = sheet.ApplyTemplate(new {
                    Total = 123.45m,
                    Completion = 0.5,
                    Issued = new DateTime(2026, 5, 21)
                }, System.Globalization.CultureInfo.GetCultureInfo("en-US"));

                Assert.Equal(3, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                string stylesXml = spreadsheet.WorkbookPart.WorkbookStylesPart!.Stylesheet.OuterXml;

                Assert.Equal(CellValues.Number, cells["A1"].DataType!.Value);
                Assert.Equal("123.45", cells["A1"].CellValue!.Text);
                Assert.Equal(CellValues.Number, cells["A2"].DataType!.Value);
                Assert.Equal("0.5", cells["A2"].CellValue!.Text);
                Assert.Equal(CellValues.Number, cells["A3"].DataType!.Value);
                Assert.DoesNotContain("{{", wsPart.Worksheet.OuterXml, StringComparison.Ordinal);
                Assert.Contains("$", stylesXml, StringComparison.Ordinal);
                Assert.Contains("0.00%", stylesXml, StringComparison.Ordinal);
                Assert.Contains("yyyy-mm-dd", stylesXml, StringComparison.OrdinalIgnoreCase);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_DurationAliasFormatsTextAndTypedCells() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.DurationAlias.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Schedule");
                sheet.Cell(1, 1).Value("Elapsed {{Duration:duration}}");
                sheet.Cell(2, 1).Value("{{Duration:duration}}");

                int replacements = sheet.ApplyTemplate(new {
                    Duration = TimeSpan.FromMinutes(1650)
                }, System.Globalization.CultureInfo.InvariantCulture);

                Assert.Equal(2, replacements);
                document.Save();
            }

            using (var spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                var wsPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
                var cells = wsPart.Worksheet!.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
                string stylesXml = spreadsheet.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.OuterXml;

                Assert.Equal("Elapsed 27:30:00", cells["A1"].InlineString!.Text!.Text);
                Assert.Equal(CellValues.Number, cells["A2"].DataType!.Value);
                AssertRoundTripNumericText(TimeSpan.FromMinutes(1650).TotalDays, cells["A2"].CellValue!.Text);
                Assert.Contains("[h]:mm:ss", stylesXml, StringComparison.OrdinalIgnoreCase);
            }
        }

        [Fact]
        public void Test_ExcelTemplate_InspectionReportsMarkersAndMissingBindings() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelTemplate.Inspect.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                var sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("Invoice {{Invoice.Number}}");
                sheet.Cell(2, 1).Value("{{Total:currency}}");
                sheet.Cell(3, 1).Value("Customer {{Customer.Name}}");
                sheet.Cell(4, 1).Value("{{Logo}}");
                sheet.Cell(5, 1).Value("Issued {{Issued:date}}");

                ExcelTemplateInspection template = document.InspectTemplate();
                Assert.Equal(5, template.TotalMarkers);
                Assert.False(template.HasBindingInfo);
                Assert.Contains("Invoice.Number", template.UniqueMarkers);
                Assert.Contains(template.Markers, marker => marker.Name == "Total"
                    && marker.Format == "currency"
                    && marker.IsWholeCell
                    && marker.CellReference == "A2");

                ExcelTemplateInspection missing = document.InspectTemplate(new Dictionary<string, object?> {
                    ["Invoice.Number"] = "INV-001",
                    ["Total"] = 10,
                    ["Logo"] = ExcelTemplateImage.FromBytes(new byte[] { 1, 2, 3 }, width: OfficeIMO.OfficeLength.Pixels(12), height: OfficeIMO.OfficeLength.Pixels(12)),
                    ["Issued"] = new DateTime(2026, 5, 28)
                });

                Assert.True(missing.HasBindingInfo);
                Assert.False(missing.AllMarkersBound);
                Assert.Single(missing.MissingMarkerNames);
                Assert.Equal("Customer.Name", missing.MissingMarkerNames[0]);
                Assert.Contains(missing.Markers, marker => marker.Name == "Total"
                    && marker.BoundValueKind == "number"
                    && marker.BoundValueTypeName == "Int32");
                Assert.Contains(missing.Markers, marker => marker.Name == "Logo"
                    && marker.BoundValueKind == "image"
                    && marker.BoundValueTypeName == "ExcelTemplateImage");
                Assert.Contains(missing.Markers, marker => marker.Name == "Issued"
                    && marker.BoundValueKind == "date/time"
                    && marker.BoundValueTypeName == "DateTime");
                InvalidOperationException missingException = Assert.Throws<InvalidOperationException>(() => missing.EnsureAllMarkersBound());
                Assert.Contains("Customer.Name", missingException.Message);

                string markdown = missing.ToMarkdown();
                Assert.Contains("# Excel Template Markers", markdown);
                Assert.Contains("| Template | A2 | Total | currency | yes | yes | number |", markdown);
                Assert.Contains("| Template | A3 | Customer.Name |  | no | no |  |", markdown);
                Assert.Contains("| Template | A4 | Logo |  | yes | yes | image |", markdown);
                Assert.Contains("| Template | A5 | Issued | date | no | yes | date/time |", markdown);

                ExcelTemplateInspection complete = sheet.InspectTemplate(new InvoiceTemplateModel {
                    Customer = new CustomerTemplateModel { Name = "Adatum" },
                    Total = 10,
                    Invoice = new InvoiceNumberTemplateModel { Number = "INV-001" },
                    Logo = ExcelTemplateImage.FromBytes(new byte[] { 4, 5, 6 }, width: OfficeIMO.OfficeLength.Pixels(12), height: OfficeIMO.OfficeLength.Pixels(12)),
                    Issued = new DateTime(2026, 5, 28)
                });

                Assert.Same(complete, complete.EnsureAllMarkersBound());
                Assert.True(complete.AllMarkersBound);
                Assert.Empty(complete.MissingMarkers);
                Assert.Contains(complete.Markers, marker => marker.Name == "Logo" && marker.BoundValueKind == "image");
                Assert.Throws<InvalidOperationException>(() => template.EnsureAllMarkersBound());
            }
        }

        private static WorksheetPart GetWorksheetPartByNameForTemplateTests(SpreadsheetDocument document, string sheetName) {
            WorkbookPart workbookPart = document.WorkbookPart!;
            Sheet sheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(item => item.Name == sheetName);
            return (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
        }

        private static Xdr.TwoCellAnchor CreateDiagramAnchor(string layoutRelId, string colorsRelId, string styleRelId, string dataRelId) {
            return new Xdr.TwoCellAnchor(
                new Xdr.FromMarker(
                    new Xdr.ColumnId("4"),
                    new Xdr.ColumnOffset("0"),
                    new Xdr.RowId("5"),
                    new Xdr.RowOffset("0")),
                new Xdr.ToMarker(
                    new Xdr.ColumnId("8"),
                    new Xdr.ColumnOffset("0"),
                    new Xdr.RowId("13"),
                    new Xdr.RowOffset("0")),
                new Xdr.GraphicFrame(
                    new Xdr.NonVisualGraphicFrameProperties(
                        new Xdr.NonVisualDrawingProperties {
                            Id = 500U,
                            Name = "Template diagram"
                        },
                        new Xdr.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks {
                            NoChangeAspect = true
                        })),
                    new Xdr.Transform(
                        new A.Offset { X = 0L, Y = 0L },
                        new A.Extents { Cx = 3200000L, Cy = 1800000L }),
                    new A.Graphic(
                        new A.GraphicData(
                            new Dgm.RelationshipIds {
                                LayoutPart = layoutRelId,
                                ColorPart = colorsRelId,
                                StylePart = styleRelId,
                                DataPart = dataRelId
                            }) {
                                Uri = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
                            })),
                new Xdr.ClientData());
        }

        private static void FeedPart(OpenXmlPart part, string xml) {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
            part.FeedData(stream);
        }

        private static string ReadPartText(OpenXmlPart part) {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using var reader = new StreamReader(stream, Encoding.UTF8);
            return reader.ReadToEnd();
        }

        private sealed class InvoiceTemplateModel {
            public CustomerTemplateModel Customer { get; set; } = new CustomerTemplateModel();
            public InvoiceNumberTemplateModel Invoice { get; set; } = new InvoiceNumberTemplateModel();
            public ExcelTemplateImage? Logo { get; set; }
            public decimal Total { get; set; }
            public DateTime Issued { get; set; }
            public double Completion { get; set; }
        }

        private sealed class InvoiceNumberTemplateModel {
            public string Number { get; set; } = string.Empty;
        }

        private sealed class CustomerTemplateModel {
            public string Name { get; set; } = string.Empty;
        }

        private sealed class RegionSheetTemplateModel {
            public string Region { get; set; } = string.Empty;
            public string Owner { get; set; } = string.Empty;
            public decimal Amount { get; set; }
        }
    }
}
