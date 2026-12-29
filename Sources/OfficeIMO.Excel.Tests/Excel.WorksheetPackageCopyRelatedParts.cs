using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Threaded = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_CopyWorksheetFrom_PackageModeCarriesDrawingsCommentsAndHyperlinks(bool targetHasCommentedSheet) {
            using MemoryStream sourceStream = CreateRelatedPartCopySource();
            using var targetStream = new MemoryStream();

            using (var sourceDocument = ExcelDocument.Load(sourceStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            using (var targetDocument = ExcelDocument.Create(targetStream)) {
                if (targetHasCommentedSheet) {
                    ExcelSheet existing = targetDocument.AddSheet("Existing");
                    existing.Cell(1, 1).Value("Existing");
                    existing.AddComment("A1", "Existing note", "Target Author");
                    existing.AddThreadedComment("B1", "Existing thread", "Target Author");
                }

                var options = new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package };
                targetDocument.ImportSheet(sourceDocument.GetSheet("Report"), "Copy1", ExcelSheetNameValidationMode.Strict, options);
                targetDocument.ImportSheet(sourceDocument.GetSheet("Report"), "Copy2", ExcelSheetNameValidationMode.Strict, options);

                AssertCopiedRelatedFeatures(targetDocument, "Copy1");
                AssertCopiedRelatedFeatures(targetDocument, "Copy2");
                Assert.Empty(targetDocument.ValidateDocument());
                targetDocument.Save();
            }

            targetStream.Position = 0;
            using (var reopened = ExcelDocument.Load(targetStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                AssertCopiedRelatedFeatures(reopened, "Copy1");
                AssertCopiedRelatedFeatures(reopened, "Copy2");
                Assert.Empty(reopened.ValidateDocument());
                if (targetHasCommentedSheet) {
                    Assert.Contains(reopened["Existing"].GetComments(), note => note.Text == "Existing note");
                    Assert.Equal("Target Author", Assert.Single(reopened["Existing"].GetThreadedComments()).Author);
                }
            }

            targetStream.Position = 0;
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(targetStream, false)) {
                WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
                List<string> threadedIds = workbookPart.WorksheetParts
                    .SelectMany(_ => _.WorksheetThreadedCommentsParts)
                    .SelectMany(_ => _.ThreadedComments!.Elements<Threaded.ThreadedComment>())
                    .Select(_ => _.Id!.Value!)
                    .ToList();
                Assert.Equal(threadedIds.Count, threadedIds.Distinct().Count());

                List<int> shapeIds = workbookPart.WorksheetParts
                    .SelectMany(_ => _.VmlDrawingParts)
                    .SelectMany(_ => Regex.Matches(ReadPartText(_), @"_x0000_s(\d+)").Cast<Match>())
                    .Select(_ => int.Parse(_.Groups[1].Value))
                    .ToList();
                // Each sheet has a shape for its note and one for the note behind its thread.
                Assert.Equal(targetHasCommentedSheet ? 6 : 4, shapeIds.Count);
                Assert.Equal(shapeIds.Count, shapeIds.Distinct().Count());

                foreach (string sheetName in new[] { "Copy1", "Copy2" }) {
                    Sheet sheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(_ => _.Name == sheetName);
                    var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
                    ChartPart chartPart = Assert.Single(worksheetPart.DrawingsPart!.ChartParts);
                    Assert.All(chartPart.ChartSpace!.Descendants<C.Formula>(), _ => Assert.Matches("^'?" + sheetName + "'?!", _.Text));
                }
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_PackageCopyPreservesAuthorsAndMentionsWhenPersonIdsCollide(bool merge) {
            using MemoryStream sourceStream = CreateRelatedPartCopySource();
            string askerId = string.Empty;
            string answererId = string.Empty;
            const string mentionedId = "{9FBA9D65-41EE-4D60-B2C5-C50955D1F198}";
            byte[] withMention;
            using (var loaded = ExcelDocument.Load(sourceStream)) {
                withMention = SdkPackageSnapshot.Edit(loaded, package => {
                    var persons = package.WorkbookPart!.WorkbookPersonParts.Single().PersonList!;
                    askerId = persons.Elements<Threaded.Person>().Single(x => x.DisplayName == "Asker").Id!.Value!;
                    answererId = persons.Elements<Threaded.Person>().Single(x => x.DisplayName == "Answerer").Id!.Value!;
                    persons.Append(new Threaded.Person { Id = mentionedId, DisplayName = "Mention-only person" });
                    persons.Save();
                    Sheet entry = package.WorkbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "Report");
                    var comment = ((WorksheetPart)package.WorkbookPart.GetPartById(entry.Id!.Value!)).WorksheetThreadedCommentsParts.Single().ThreadedComments!
                        .Elements<Threaded.ThreadedComment>().First();
                    comment.Append(new Threaded.ThreadedCommentMentions(new Threaded.Mention {
                        MentionpersonId = mentionedId, MentionId = "{FDD20561-DB28-4F09-8680-2DB2FFB9F02A}", StartIndex = 0U, Length = 2U
                    }));
                    comment.Ancestors<Threaded.ThreadedComments>().Single().Save();
                });
            }
            using var editedSource = new MemoryStream();
            using (var source = ExcelDocument.Load(new MemoryStream(withMention))) {
                source.DuplicateSheet(source.GetSheet("Report"), "Second");
                source.Save(editedSource);
            }
            editedSource.Position = 0;
            using var targetStream = new MemoryStream();
            using (var source = ExcelDocument.Load(editedSource, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            using (var created = ExcelDocument.Create()) {
                ExcelSheet createdExisting = created.AddSheet("Existing");
                createdExisting.AddThreadedComment("A1", "Existing 1", "Other person 1");
                createdExisting.AddThreadedComment("A2", "Existing 2", "Other person 2");
                createdExisting.AddThreadedComment("A3", "Existing 3", "Other person 3");
                using var target = SdkPackageSnapshot.EditAndLoad(created, package => {
                    var targetPeople = package.WorkbookPart!.WorkbookPersonParts.Single().PersonList!;
                    var person1 = targetPeople.Elements<Threaded.Person>().Single(x => x.DisplayName == "Other person 1");
                    var person2 = targetPeople.Elements<Threaded.Person>().Single(x => x.DisplayName == "Other person 2");
                    var person3 = targetPeople.Elements<Threaded.Person>().Single(x => x.DisplayName == "Other person 3");
                    string original1 = person1.Id!.Value!, original2 = person2.Id!.Value!, original3 = person3.Id!.Value!;
                    person1.Id = askerId; person2.Id = answererId; person3.Id = mentionedId;
                    foreach (var comment in package.WorkbookPart.WorksheetParts.Single().WorksheetThreadedCommentsParts.Single().ThreadedComments!.Elements<Threaded.ThreadedComment>()) {
                        if (comment.PersonId == original1) comment.PersonId = askerId;
                        if (comment.PersonId == original2) comment.PersonId = answererId;
                        if (comment.PersonId == original3) comment.PersonId = mentionedId;
                    }
                });
                if (merge) {
                    target.MergeWorkbookFrom(source, new ExcelWorkbookMergeOptions {
                        SheetNames = new[] { "Report", "Second" }, SheetNamePrefix = "Imported ", CopyMode = ExcelWorksheetCopyMode.Package
                    });
                } else {
                    var options = new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package };
                    target.ImportSheet(source.GetSheet("Report"), "Imported Report", ExcelSheetNameValidationMode.Strict, options);
                    target.ImportSheet(source.GetSheet("Second"), "Imported Second", ExcelSheetNameValidationMode.Strict, options);
                }
                target.Save(targetStream);
            }
            targetStream.Position = 0;
            using var reopened = ExcelDocument.Load(targetStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            using var savedTarget = SdkPackageSnapshot.Open(targetStream.ToArray());
            Assert.Equal(new[] { "Other person 1", "Other person 2", "Other person 3" }, reopened["Existing"].GetThreadedComments().Select(x => x.Author));
            foreach (string name in new[] { "Imported Report", "Imported Second" }) {
                AssertCopiedRelatedFeatures(reopened, name);
                var comments = reopened[name].GetThreadedComments();
                Assert.Equal("Asker", comments.Single(x => x.ParentId == null).Author);
                Assert.Equal("Answerer", comments.Single(x => x.ParentId != null).Author);
                var part = savedTarget.Worksheet(name).WorksheetThreadedCommentsParts.Single();
                var mention = Assert.Single(part.ThreadedComments!.Descendants<Threaded.Mention>());
                var people = savedTarget.WorkbookPart.WorkbookPersonParts.Single().PersonList!;
                Assert.Equal("Mention-only person", people.Elements<Threaded.Person>().Single(x => x.Id == mention.MentionpersonId).DisplayName!.Value);
            }
            var firstComments = reopened["Imported Report"].GetThreadedComments();
            var secondComments = reopened["Imported Second"].GetThreadedComments();
            Assert.Equal(firstComments.Single(x => x.ParentId == null).PersonId, secondComments.Single(x => x.ParentId == null).PersonId);
            Assert.Equal(firstComments.Single(x => x.ParentId != null).PersonId, secondComments.Single(x => x.ParentId != null).PersonId);
            var firstMention = savedTarget.Worksheet("Imported Report").WorksheetThreadedCommentsParts.Single().ThreadedComments!.Descendants<Threaded.Mention>().Single();
            var secondMention = savedTarget.Worksheet("Imported Second").WorksheetThreadedCommentsParts.Single().ThreadedComments!.Descendants<Threaded.Mention>().Single();
            Assert.Equal(firstMention.MentionpersonId!.Value, secondMention.MentionpersonId!.Value);
            var ids = reopened.Sheets.SelectMany(x => x.GetThreadedComments()).Select(x => x.Id).ToArray();
            Assert.Equal(ids.Length, ids.Distinct().Count());
            Assert.Empty(reopened.ValidateDocument());
        }

        [Fact]
        public void Test_PackageCopyDoesNotAttributeUnknownSourcePersonToTarget() {
            using MemoryStream sourceStream = CreateRelatedPartCopySource();
            string missingId;
            using (var sourcePackage = SpreadsheetDocument.Open(sourceStream, true)) {
                var people = sourcePackage.WorkbookPart!.WorkbookPersonParts.Single().PersonList!;
                var person = people.Elements<Threaded.Person>().Single(x => x.DisplayName == "Asker");
                missingId = person.Id!.Value!;
                person.Remove();
                people.Save();
            }
            sourceStream.Position = 0;
            using var targetStream = new MemoryStream();
            using (var source = ExcelDocument.Load(sourceStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            using (var created = ExcelDocument.Create()) {
                using (var savedSource = SdkPackageSnapshot.Open(sourceStream.ToArray())) Assert.DoesNotContain(savedSource.WorkbookPart.WorkbookPersonParts.Single().PersonList!.Elements<Threaded.Person>(), x => x.Id == missingId);
                Assert.Null(source["Report"].GetThreadedComments().Single(x => x.ParentId == null).Author);
                created.AddSheet("Existing").AddThreadedComment("A1", "Existing", "Unrelated");
                using var target = SdkPackageSnapshot.EditAndLoad(created, package => {
                    var person = package.WorkbookPart!.WorkbookPersonParts.Single().PersonList!.Elements<Threaded.Person>().Single();
                    person.Id = missingId;
                    package.WorkbookPart.WorksheetParts.Single().WorksheetThreadedCommentsParts.Single().ThreadedComments!.Elements<Threaded.ThreadedComment>().Single().PersonId = missingId;
                });
                target.ImportSheet(source.GetSheet("Report"), "Imported", ExcelSheetNameValidationMode.Strict,
                    new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package });
                target.Save(targetStream);
            }
            targetStream.Position = 0;
            using var reopened = ExcelDocument.Load(targetStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            Assert.Equal("Unrelated", Assert.Single(reopened["Existing"].GetThreadedComments()).Author);
            Assert.Null(reopened["Imported"].GetThreadedComments().Single(x => x.ParentId == null).Author);
        }

        [Fact]
        public void Test_CopyWorksheet_WithinWorkbookCarriesDrawingsCommentsAndHyperlinks() {
            using MemoryStream stream = CreateRelatedPartCopySource();
            using (var document = ExcelDocument.Load(stream)) {
                document.DuplicateSheet(document.GetSheet("Report"), "Copy1");
                document.DuplicateSheet(document.GetSheet("Report"), "Copy2");

                AssertCopiedRelatedFeatures(document, "Report");
                AssertCopiedRelatedFeatures(document, "Copy1");
                AssertCopiedRelatedFeatures(document, "Copy2");
                Assert.Empty(document.ValidateDocument());
                document.Save();
            }

            stream.Position = 0;
            using var reopened = ExcelDocument.Load(stream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            AssertCopiedRelatedFeatures(reopened, "Report");
            AssertCopiedRelatedFeatures(reopened, "Copy1");
            AssertCopiedRelatedFeatures(reopened, "Copy2");
            Assert.Empty(reopened.ValidateDocument());
            List<string> threadedIds = reopened.Sheets
                .SelectMany(_ => _.GetThreadedComments())
                .Select(_ => _.Id!)
                .ToList();
            Assert.Equal(6, threadedIds.Count);
            Assert.Equal(6, threadedIds.Distinct().Count());
        }

        [Fact]
        public void Test_CopyWorksheetFrom_PackageModeDropsSlicerFramesAndRemapsCompatShapeIds() {
            using MemoryStream sourceStream = CreateRelatedPartCopySource();
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(sourceStream, true)) {
                DrawingsPart drawingsPart = spreadsheet.WorkbookPart!.WorksheetParts.Single().DrawingsPart!;
                string anchors = "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
                    + "<mc:Choice xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\" Requires=\"sle15\">"
                    + RelatedPartCopyFrameAnchor("10", "Region", "http://schemas.microsoft.com/office/drawing/2010/slicer")
                    + "</mc:Choice><mc:Fallback/></mc:AlternateContent>"
                    + RelatedPartCopyFrameAnchor("11", "Timeline", "http://schemas.microsoft.com/office/drawing/2012/timeslicer")
                    + "<xdr:twoCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
                    + "<xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
                    + "<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
                    + "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"12\" name=\"Linked shape\">"
                    + "<a:extLst><a:ext uri=\"{63B3BB69-23CF-44E3-9099-C40C66FF867C}\">"
                    + "<a14:compatExt xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" spid=\"_x0000_s1025\"/>"
                    + "</a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>";
                string drawingXml = Regex.Replace(ReadPartText(drawingsPart), @"</(\w+:)?wsDr>\s*$", _ => anchors + _.Value);
                using var replacement = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(drawingXml));
                drawingsPart.FeedData(replacement);
            }

            sourceStream.Position = 0;
            using var targetStream = new MemoryStream();
            using (var sourceDocument = ExcelDocument.Load(sourceStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            using (var targetDocument = ExcelDocument.Create(targetStream)) {
                targetDocument.AddSheet("Existing").AddComment("A1", "Existing note", "Target Author");
                targetDocument.ImportSheet(sourceDocument.GetSheet("Report"), "Copy", ExcelSheetNameValidationMode.Strict, new ExcelSheetImportOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package
                });
                targetDocument.Save();
            }

            targetStream.Position = 0;
            using (var reopened = ExcelDocument.Load(targetStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                AssertCopiedRelatedFeatures(reopened, "Copy");
                Assert.Empty(reopened.ValidateDocument());
            }

            targetStream.Position = 0;
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(targetStream, false)) {
                WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
                Sheet sheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(_ => _.Name == "Copy");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
                string drawingXml = ReadPartText(worksheetPart.DrawingsPart!);
                Assert.DoesNotContain("drawing/2010/slicer", drawingXml);
                Assert.DoesNotContain("drawing/2012/timeslicer", drawingXml);

                string vmlShapeId = Regex.Match(ReadPartText(Assert.Single(worksheetPart.VmlDrawingParts)), @"_x0000_s\d+").Value;
                Assert.NotEqual("_x0000_s1025", vmlShapeId);
                Assert.Contains("spid=\"" + vmlShapeId + "\"", drawingXml);
            }
        }

        [Fact]
        public void Test_CopyWorksheetFrom_PackageModeRemapsChartTableAndDefinedNameReferences() {
            using MemoryStream sourceStream = CreateRelatedPartCopySource();
            using (var source = ExcelDocument.Load(sourceStream)) {
                source["Report"].AddTable("A1:B3", true, "SalesTable", ExcelTableStyle.TableStyleMedium2);
                source.Save();
            }
            sourceStream.Position = 0;
            using (SpreadsheetDocument source = SpreadsheetDocument.Open(sourceStream, true)) {
                WorkbookPart workbook = source.WorkbookPart!;
                workbook.Workbook.DefinedNames = new DefinedNames(new DefinedName { Name = "ChartOnlyName", Text = "Report!$A$2:$A$3" });
                var formulas = workbook.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Formula>().ToList();
                formulas[0].Text = "[0]!ChartOnlyName";
                formulas[1].Text = "SalesTable[Sales]";
                workbook.Workbook.Save();
                workbook.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!.Save();
            }
            sourceStream.Position = 0;
            using var targetStream = new MemoryStream();
            using (var source = ExcelDocument.Load(sourceStream, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            using (var target = ExcelDocument.Create(targetStream)) {
                var existing = target.AddSheet("Existing");
                existing.Cell(1, 1).Value("Sales");
                existing.Cell(2, 1).Value(1);
                existing.AddTable("A1:A2", true, "SalesTable", ExcelTableStyle.TableStyleMedium2);
                target.ImportSheet(source.GetSheet("Report"), "Copy", ExcelSheetNameValidationMode.Strict,
                    new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package });
                target.Save();
            }
            targetStream.Position = 0;
            using var result = SpreadsheetDocument.Open(targetStream, false);
            WorkbookPart resultWorkbook = result.WorkbookPart!;
            Sheet copy = resultWorkbook.Workbook.Sheets!.Elements<Sheet>().Single(x => x.Name == "Copy");
            var part = (WorksheetPart)resultWorkbook.GetPartById(copy.Id!.Value!);
            string copiedTable = Assert.Single(part.TableDefinitionParts).Table!.Name!.Value!;
            Assert.NotEqual("SalesTable", copiedTable);
            var copiedFormulas = part.DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Formula>().Select(x => x.Text).ToList();
            Assert.Contains("'Copy'!ChartOnlyName", copiedFormulas);
            Assert.Contains(copiedTable + "[Sales]", copiedFormulas);
            Assert.Contains(resultWorkbook.Workbook.DefinedNames!.Elements<DefinedName>(), x => x.Name == "ChartOnlyName" && x.Text!.Contains("Copy"));
        }

        [Fact]
        public void Test_CopyWorksheetFrom_PackageModeRemapsChartExternalWorkbookIndexes() {
            string sourcePath = Path.Combine(_directoryWithFiles, "ChartExternalSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "ChartExternalTarget.xlsx");
            using (var source = ExcelDocument.Create(sourcePath)) {
                var sheet = source.AddSheet("Report");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value("Category");
                sheet.Cell(1, 2).Value("Series");
                sheet.Cell(2, 2).Value(1);
                sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { Row = 4, Column = 1 });
                source.Save();
            }
            using (var target = ExcelDocument.Create(targetPath)) {
                target.AddSheet("Existing");
                target.Save();
            }
            AddExternalWorkbookReference(sourcePath);
            AddExternalWorkbookReference(targetPath);
            using (SpreadsheetDocument source = SpreadsheetDocument.Open(sourcePath, true)) {
                ChartPart chart = source.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single();
                chart.ChartSpace!.Descendants<C.Formula>().First().Text = "[1]Sheet1!$A$1:$A$2";
                chart.ChartSpace.Save();
            }
            using (var source = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            using (var target = ExcelDocument.Load(targetPath)) {
                target.ImportSheet(source.GetSheet("Report"), "Copy", ExcelSheetNameValidationMode.Strict,
                    new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package, CopyExternalWorkbookReferences = true });
                target.Save();
            }
            using (SpreadsheetDocument result = SpreadsheetDocument.Open(targetPath, false)) {
                WorkbookPart workbook = result.WorkbookPart!;
                Sheet copy = workbook.Workbook.Sheets!.Elements<Sheet>().Single(x => x.Name == "Copy");
                var part = (WorksheetPart)workbook.GetPartById(copy.Id!.Value!);
                Assert.Contains(part.DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Formula>(), x => x.Text == "[2]Sheet1!$A$1:$A$2");
            }
            File.Delete(sourcePath);
            File.Delete(targetPath);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_CopyWorksheetPreservesChartSheetScopedName(bool useCopyFrom) {
            using MemoryStream stream = CreateRelatedPartCopySource();
            using (SpreadsheetDocument source = SpreadsheetDocument.Open(stream, true)) {
                WorkbookPart workbook = source.WorkbookPart!;
                workbook.Workbook.DefinedNames = new DefinedNames(new DefinedName { Name = "ChartLocal", LocalSheetId = 0U, Text = "Report!$A$2:$A$3" });
                var chart = workbook.WorksheetParts.Single().DrawingsPart!.ChartParts.Single();
                chart.ChartSpace!.Descendants<C.Formula>().First().Text = "Report!ChartLocal";
                chart.ChartSpace.Save();
                workbook.Workbook.Save();
            }
            stream.Position = 0;
            using (var document = ExcelDocument.Load(stream)) {
                if (useCopyFrom) {
                    document.ImportSheet(document.GetSheet("Report"), "Copy", ExcelSheetNameValidationMode.Strict,
                        new ExcelSheetImportOptions { CopyMode = ExcelWorksheetCopyMode.Package });
                } else {
                    document.DuplicateSheet(document.GetSheet("Report"), "Copy");
                }
                document.Save();
            }
            stream.Position = 0;
            using SpreadsheetDocument result = SpreadsheetDocument.Open(stream, false);
            WorkbookPart resultWorkbook = result.WorkbookPart!;
            Assert.Contains(resultWorkbook.Workbook.DefinedNames!.Elements<DefinedName>(),
                x => x.Name == "ChartLocal" && x.LocalSheetId?.Value == 1U && x.Text!.Contains("Copy"));
            Sheet copy = resultWorkbook.Workbook.Sheets!.Elements<Sheet>().Single(x => x.Name == "Copy");
            var part = (WorksheetPart)resultWorkbook.GetPartById(copy.Id!.Value!);
            Assert.Contains(part.DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<C.Formula>(), x => x.Text!.Contains("Copy") && x.Text.Contains("ChartLocal"));
        }

        private static string RelatedPartCopyFrameAnchor(string id, string name, string graphicDataUri) {
            return "<xdr:twoCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
                + "<xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
                + "<xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
                + "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"" + id + "\" name=\"" + name + "\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
                + "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
                + "<a:graphic><a:graphicData uri=\"" + graphicDataUri + "\"/></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>";
        }

        private MemoryStream CreateRelatedPartCopySource() {
            var stream = new MemoryStream();
            using (var document = ExcelDocument.Create(stream)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10);
                sheet.Cell(3, 1).Value("South");
                sheet.Cell(3, 2).Value(20);
                sheet.AddImage(5, 1, File.ReadAllBytes(Path.Combine(_directoryWithImages, "EvotecLogo.png")), new ExcelImageOptions { ContentType = "image/png", Name = "Logo" });
                sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new ExcelChartOptions { Row = 5, Column = 4, Title = "Sales" });
                sheet.AddComment("D1", "Check the totals", "Reviewer");
                ExcelThreadedCommentResult thread = sheet.AddThreadedComment("E1", "Is this final?", "Asker");
                sheet.AddThreadedComment("E1", "Yes", "Answerer", parentId: thread.Id);
                sheet.AddHyperlink("F1", new Uri("https://example.com/report"), new OfficeIMO.Excel.ExcelHyperlinkOptions { Display = "Report link" });
                document.Save();
            }

            stream.Position = 0;
            return stream;
        }

        private static void AssertCopiedRelatedFeatures(ExcelDocument document, string sheetName) {
            ExcelSheet sheet = document[sheetName];
            Assert.Equal("Logo", Assert.Single(sheet.Images).Name);
            Assert.Single(sheet.Charts);

            // The thread on E1 brings the note behind it.
            Assert.Equal(2, sheet.GetComments().Count);
            ExcelCommentInfo comment = Assert.Single(sheet.GetComments(), note => note.CellReference == "D1");
            Assert.Equal("Check the totals", comment.Text);
            Assert.Equal("Reviewer", comment.Author);

            IReadOnlyList<ExcelThreadedCommentInfo> threaded = sheet.GetThreadedComments();
            Assert.Equal(2, threaded.Count);
            ExcelThreadedCommentInfo root = Assert.Single(threaded, _ => _.ParentId == null);
            ExcelThreadedCommentInfo reply = Assert.Single(threaded, _ => _.ParentId != null);
            Assert.Equal("E1", root.CellReference);
            Assert.Equal("Asker", root.Author);
            Assert.Equal("Is this final?", root.Text);
            Assert.Equal(root.Id, reply.ParentId);
            Assert.Equal("Answerer", reply.Author);

            ExcelHyperlinkInfo hyperlink = sheet.GetHyperlinks()["F1"];
            Assert.True(hyperlink.IsExternal);
            Assert.Equal("https://example.com/report", hyperlink.Target);
        }
    }
}
