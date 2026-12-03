using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Merge_KeepsTerminalBodyExtensionsAfterRepeatedAppends() {
            using WordDocument destination = WordDocument.Create();
            destination.AddParagraph("Destination");
            AddExtension(destination, "Destination extension");
            using WordDocument source = WordDocument.Create();
            source.AddParagraph("Source");
            AddExtension(source, "Source extension");

            destination.AppendDocument(source);
            destination.AddParagraph("Between appends");
            AssertTerminalExtensions(WordPartXml.Body(destination), "Source extension", "Destination extension");

            using WordDocument next = WordDocument.Create();
            next.AddParagraph("Next source");
            AddExtension(next, "Next source first extension");
            AddExtension(next, "Next source second extension");
            destination.AppendDocument(next);
            string[] expected = { "Next source first extension", "Next source second extension", "Source extension", "Destination extension" };
            AssertTerminalExtensions(WordPartXml.Body(destination), expected);
            using var bytes = new MemoryStream(destination.ToBytes());
            using WordprocessingDocument saved = WordprocessingDocument.Open(bytes, false);
            AssertTerminalExtensions(saved.MainDocumentPart!.Document.Body!, expected);

            static void AssertTerminalExtensions(Body body, params string[] expected) {
                OpenXmlElementList children = body.ChildElements;
                Assert.Equal(expected.Length, children.Count(element => element.LocalName == "extLst"));
                OpenXmlElement[] suffix = children.Skip(children.Count - expected.Length - 1).ToArray();
                Assert.IsType<SectionProperties>(suffix[0]);
                Assert.Equal(expected, suffix.Skip(1).Select(element => element.InnerText));
                Assert.All(suffix.Skip(1), element => Assert.Equal("extLst", element.LocalName));
            }

            static void AddExtension(WordDocument document, string text) {
                var markup = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:merge-trivia");
                markup.Append(new Paragraph(new Run(new Text(text))));
                WordPartXml.EditBody(document, body => body.Append(markup));
            }
        }

        [Fact]
        public void Merge_PreservesBothImagePartsOfAnSvgPicture() {
            using WordDocument source = WordDocument.Create();
            string svgPath = Path.Combine(_directoryWithImages, "Sample.svg");
            source.AddParagraph().AddImage(svgPath, global::OfficeIMO.OfficeLength.Pixels(50), global::OfficeIMO.OfficeLength.Pixels(50));
            using WordDocument destination = WordDocument.Create();

            destination.AppendDocument(source);

            using var bytes = new MemoryStream(destination.ToBytes());
            using WordprocessingDocument saved = WordprocessingDocument.Open(bytes, false);
            MainDocumentPart main = saved.MainDocumentPart!;
            var png = Assert.Single(main.Document!.Descendants<DocumentFormat.OpenXml.Drawing.Blip>());
            OpenXmlElement svg = Assert.Single(png.Descendants(), node => node.LocalName == "svgBlip");
            string svgId = svg.GetAttribute("embed", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Value!;
            Assert.Equal("image/png", main.GetPartById(png.Embed!.Value!).ContentType);
            Assert.Equal("image/svg+xml", main.GetPartById(svgId).ContentType);
        }

        [Fact]
        public void Merge_PreservesFallbackStyleAndBodyAnnotations() {
            const string styleId = "CompatibilityBody";
            using WordDocument destination = WordDocument.Create();
            destination.AddParagraph("Destination").SetStyleId(styleId);
            WordPartXml.EditStyles(destination, styles => styles.Append(CreateStyle("AA0000")));
            using WordDocument source = WordDocument.Create();
            WordParagraph imported = source.AddParagraph("Imported");
            imported.SetStyleId(styleId);
            WordPartXml.EditStyles(source, styles => styles.Append(CreateStyle("0000AA")));
            source.AddParagraph("Final");
            WordPartXml.EditBody(source, body => body.Elements<Paragraph>().Single(node => node.InnerText == "Imported")
                .InsertAfterSelf(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!-- merge annotation -->")));

            destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = WordStyleConflictMode.Rename });

            byte[] output = destination.ToBytes();
            using (var bytes = new MemoryStream(output))
            using (WordprocessingDocument saved = WordprocessingDocument.Open(bytes, false)) {
                MainDocumentPart main = saved.MainDocumentPart!;
                Paragraph paragraph = Assert.Single(main.Document!.Body!.Elements<Paragraph>(), node => node.InnerText == "Imported");
                string assigned = paragraph.ParagraphProperties!.ParagraphStyleId!.Val!.Value!;
                Assert.NotEqual(styleId, assigned);
                Style definition = Assert.Single(main.StyleDefinitionsPart!.Styles!.Elements<Style>(), node => node.StyleId?.Value == assigned);
                AlternateContentFallback fallback = Assert.Single(definition.Descendants<AlternateContentFallback>());
                Assert.Equal("0000AA", Assert.Single(fallback.Elements<Color>()).Val!.Value);
            }
            using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(output));
            using var body = new StreamReader(archive.GetEntry("word/document.xml")!.Open());
            Assert.Contains("<!-- merge annotation -->", body.ReadToEnd(), StringComparison.Ordinal);

            static Style CreateStyle(string fallbackColor) {
                var choice = new AlternateContentChoice(new Color { Val = "111111" }) { Requires = "w14" };
                choice.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
                var fallback = new AlternateContentFallback(new Color { Val = fallbackColor });
                return new Style(new StyleName { Val = "Compatibility body" },
                    new StyleRunProperties(new AlternateContent(choice, fallback))) {
                    Type = StyleValues.Paragraph, StyleId = styleId
                };
            }
        }

        [Theory]
        [InlineData(WordStyleConflictMode.KeepTarget)]
        [InlineData(WordStyleConflictMode.Rename)]
        public void MergeImportsUsedStylesAndDependenciesWithoutUnusedSourceStyles(WordStyleConflictMode mode) {
            using WordDocument destination = WordDocument.Create();
            destination.AddParagraph("Destination paragraph");
            WordPartXml.EditStyles(destination, styles => {
                styles.RemoveAllChildren();
                styles.Append(new Style(new StyleName { Val = "Normal" }) {
                    Type = StyleValues.Paragraph, StyleId = "Normal", Default = true
                });
            });

            using WordDocument source = WordDocument.Create();
            source.AddParagraph("Source paragraph").SetStyleId("UsedBody");
            source.AddTable(1, 1).SetStyleId("UsedTable");
            var sourceStyles = new Styles(
                new Style(new StyleName { Val = "Normal" }) {
                    Type = StyleValues.Paragraph, StyleId = "Normal", Default = true
                },
                new Style(new StyleName { Val = "Base body" }, new BasedOn { Val = "Normal" }) {
                    Type = StyleValues.Paragraph, StyleId = "BaseBody"
                },
                new Style(new StyleName { Val = "Used body" }, new BasedOn { Val = "BaseBody" },
                    new NextParagraphStyle { Val = "NextBody" }, new LinkedStyle { Val = "UsedCharacter" }) {
                    Type = StyleValues.Paragraph, StyleId = "UsedBody"
                },
                new Style(new StyleName { Val = "Next body" }, new BasedOn { Val = "Normal" }) {
                    Type = StyleValues.Paragraph, StyleId = "NextBody"
                },
                new Style(new StyleName { Val = "Used character" }, new BasedOn { Val = "DefaultParagraphFont" },
                    new LinkedStyle { Val = "UsedBody" }) {
                    Type = StyleValues.Character, StyleId = "UsedCharacter"
                },
                new Style(new StyleName { Val = "Default paragraph font" }) {
                    Type = StyleValues.Character, StyleId = "DefaultParagraphFont", Default = true
                },
                new Style(new StyleName { Val = "Normal table" }) {
                    Type = StyleValues.Table, StyleId = "TableNormal", Default = true
                },
                new Style(new StyleName { Val = "Used table" }, new BasedOn { Val = "TableNormal" },
                    new StyleTableProperties(new Shading { Val = ShadingPatternValues.Clear, Fill = "A1B2C3" })) {
                    Type = StyleValues.Table, StyleId = "UsedTable"
                },
                new Style(new StyleName { Val = "Unused table" }, new BasedOn { Val = "TableNormal" }) {
                    Type = StyleValues.Table, StyleId = "UnusedTable"
                },
                new Style(new StyleName { Val = "Unused paragraph" }) {
                    Type = StyleValues.Paragraph, StyleId = "UnusedParagraph"
                });
            WordPartXml.EditStyles(source, styles => {
                styles.RemoveAllChildren();
                styles.Append(sourceStyles.ChildElements.Select(child => child.CloneNode(true)));
            });
            string sourceStylesBefore = WordPartXml.Styles(source).OuterXml;

            destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = mode });

            Assert.Equal(sourceStylesBefore, WordPartXml.Styles(source).OuterXml);
            using var savedStream = new MemoryStream(destination.ToBytes(), writable: false);
            using WordprocessingDocument saved = WordprocessingDocument.Open(savedStream, false);
            Styles savedStyles = saved.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            string[] styleIds = savedStyles.Elements<Style>().Select(style => style.StyleId!.Value!).ToArray();
            Assert.DoesNotContain("UnusedTable", styleIds);
            Assert.DoesNotContain("UnusedParagraph", styleIds);
            foreach (string styleId in new[] { "Normal", "BaseBody", "UsedBody", "NextBody", "UsedCharacter", "DefaultParagraphFont", "TableNormal", "UsedTable" }) {
                Assert.Contains(styleId, styleIds);
            }
            Style bodyStyle = savedStyles.Elements<Style>().Single(style => style.StyleId == "UsedBody");
            Assert.Equal("BaseBody", bodyStyle.BasedOn!.Val!.Value);
            Assert.Equal("NextBody", bodyStyle.NextParagraphStyle!.Val!.Value);
            Assert.Equal("UsedCharacter", bodyStyle.LinkedStyle!.Val!.Value);
            Style tableStyle = savedStyles.Elements<Style>().Single(style => style.StyleId == "UsedTable");
            Assert.Equal("TableNormal", tableStyle.BasedOn!.Val!.Value);
            Assert.Equal("A1B2C3", tableStyle.StyleTableProperties!.Shading!.Fill!.Value);
            Assert.Contains(saved.MainDocumentPart.Document.Body!.Elements<Paragraph>(), paragraph =>
                paragraph.InnerText == "Source paragraph" && paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "UsedBody");
            Assert.Equal("UsedTable", saved.MainDocumentPart.Document.Body.Elements<Table>().Single()
                .GetFirstChild<TableProperties>()!.TableStyle!.Val!.Value);
            Assert.Empty(new OpenXmlValidator().Validate(saved));
        }

        [Theory]
        [InlineData(false, WordStyleConflictMode.KeepTarget)]
        [InlineData(true, WordStyleConflictMode.KeepTarget)]
        [InlineData(false, WordStyleConflictMode.Rename)]
        [InlineData(true, WordStyleConflictMode.Rename)]
        public void Merge_LiveHeaderFooterTableEditsPreserveGeometryWithoutChangingSource(bool footer, WordStyleConflictMode mode) {
            using var sourceStream = new MemoryStream();
            using WordDocument source = WordDocument.Create(sourceStream);
            source.AddParagraph("SOURCE");
            WordHeaderFooter story = footer ? source.PageSetup.Footer : source.PageSetup.Header;
            WordTable removed = story.AddTable(1, 2);
            removed.ColumnWidth = Widths(72, 144);
            removed.Rows[0].Cells[0].Paragraphs[0].Text = "REMOVED";
            WordTable authored = story.AddTable(1, 2);
            authored.ColumnWidth = Widths(72, 144);
            authored.GridColumnWidth = new List<global::OfficeIMO.OfficeLength> {
                global::OfficeIMO.OfficeLength.Points(105), global::OfficeIMO.OfficeLength.Points(135)
            };
            authored.Rows[0].Cells[0].Paragraphs[0].Text = "AUTHORED";
            source.Save();
            removed.Remove();
            WordTable added = story.AddTable(1, 2);
            added.ColumnWidth = Widths(72, 144);
            added.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Points(90));
            added.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Points(150));
            added.Rows[0].Cells[0].Paragraphs[0].Text = "ADDED";
            MainDocumentPart sourceMain = source._wordprocessingDocument.MainDocumentPart!;
            OpenXmlPart sourcePart = footer ? sourceMain.FooterParts.Single() : sourceMain.HeaderParts.Single();
            HeaderPart unrelated = sourceMain.AddNewPart<HeaderPart>();
            using (var content = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(
                "<w:hdr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>"))) unrelated.FeedData(content);
            string sourceDom = sourcePart.RootElement!.OuterXml;
            byte[] sourcePayload = PartBytes(sourcePart);
            byte[] originalStream = sourceStream.ToArray();
            Assert.False(unrelated.IsRootElementLoaded);

            using WordDocument destination = WordDocument.Create();
            destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = mode });
            using var bytes = new MemoryStream(destination.ToBytes());
            using WordprocessingDocument saved = WordprocessingDocument.Open(bytes, false);
            OpenXmlPart outputPart = footer ? saved.MainDocumentPart!.FooterParts.Single() : saved.MainDocumentPart!.HeaderParts.Single();
            Table[] tables = outputPart.RootElement!.Elements<Table>().ToArray();
            Assert.Equal(new[] { "AUTHORED", "ADDED" }, tables.Select(table => table.InnerText));
            Assert.Equal(new[] { "2100", "2700" }, tables[0].GetFirstChild<TableGrid>()!.Elements<GridColumn>().Select(column => column.Width!.Value));
            Assert.Equal(new[] { "1800", "3000" }, tables[1].GetFirstChild<TableGrid>()!.Elements<GridColumn>().Select(column => column.Width!.Value));
            Assert.Equal(sourceDom, sourcePart.RootElement!.OuterXml);
            Assert.Equal(sourcePayload, PartBytes(sourcePart));
            Assert.Equal(originalStream, sourceStream.ToArray());
            Assert.False(unrelated.IsRootElementLoaded);

            static List<WordTableWidth?> Widths(double first, double second) => new() {
                WordTableWidth.Length(global::OfficeIMO.OfficeLength.Points(first)),
                WordTableWidth.Length(global::OfficeIMO.OfficeLength.Points(second))
            };
            static byte[] PartBytes(OpenXmlPart part) {
                using Stream payload = part.GetStream(FileMode.Open, FileAccess.Read);
                using var buffer = new MemoryStream();
                payload.CopyTo(buffer);
                return buffer.ToArray();
            }
        }

        [Fact]
        public void Test_MergeRewritesOuterBookmarkOperandWithoutMovingNestedField() {
            using WordDocument destination = WordDocument.Create();
            using WordDocument source = WordDocument.Create();
            destination.AddParagraph("Destination").AddBookmark("MyBookmark");
            source.AddParagraph("Source").AddBookmark("MyBookmark");
            var paragraph = new Paragraph(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" REF MyBookmark ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" DATE ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("date")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
                new Run(new FieldCode(" \\h ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("old")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            WordPartXml.EditBody(source, body => body.InsertBefore(paragraph, body.Elements<SectionProperties>().Last()));
            destination.AppendDocument(source);
            Paragraph merged = WordPartXml.Body(destination).Elements<Paragraph>().Single(x => x.Descendants<FieldCode>().Count() == 3);
            string[] codes = merged.Descendants<FieldCode>().Select(x => x.Text).ToArray();
            string renamed = WordPartXml.Body(destination).Descendants<BookmarkStart>().Last().Name!.Value!;
            Assert.Contains(renamed, codes[0]);
            Assert.Equal(" DATE ", codes[1]);
            Assert.Equal(" \\h ", codes[2]);
        }

        [Fact]
        public void Test_MergePreservesNestedFieldOrderAndQuotedLiteral() {
            using WordDocument destination = WordDocument.Create();
            using WordDocument source = WordDocument.Create();
            destination.AddParagraph("Destination").AddBookmark("MyBookmark");
            source.AddParagraph("Source").AddBookmark("MyBookmark");
            var paragraph = new Paragraph(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" IF ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" REF MyBookmark ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("1")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
                new Run(new FieldCode(" = 1 \"MyBookmark\" \"fallback\" ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("result")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            WordPartXml.EditBody(source, body => body.InsertBefore(paragraph, body.Elements<SectionProperties>().Last()));
            destination.AppendDocument(source);
            Paragraph merged = WordPartXml.Body(destination).Elements<Paragraph>().Single(x => x.Descendants<FieldCode>().Count() == 3);
            string[] codes = merged.Descendants<FieldCode>().Select(x => x.Text).ToArray();
            string newName = WordPartXml.Body(destination).Descendants<BookmarkStart>().Last().Name!.Value!;
            Assert.Equal(" IF ", codes[0]);
            Assert.Contains(newName, codes[1]);
            Assert.Equal(" = 1 \"MyBookmark\" \"fallback\" ", codes[2]);
        }

        [Fact]
        public void Test_MergeRenamePreservesStyleBasedNumbering() {
            string destinationPath = Path.Combine(_directoryWithFiles, "MergeNumberStyleBase.docx");
            string sourcePath = Path.Combine(_directoryWithFiles, "MergeNumberStyleSource.docx");
            CreateHeadingDocument(destinationPath, "Destination heading", "FF0000");
            CreateHeadingDocument(sourcePath, "Source heading", "FF0000");
            SetHeadingNumbering(destinationPath, NumberFormatValues.Decimal);
            SetHeadingNumbering(sourcePath, NumberFormatValues.Bullet);
            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = WordStyleConflictMode.Rename });
                Assert.NotEqual(destination.Paragraphs.Single(x => x.Text == "Destination heading").StyleId,
                    destination.Paragraphs.Single(x => x.Text == "Source heading").StyleId);
            }
        }

        private static void SetHeadingNumbering(string path, NumberFormatValues format) {
            using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
            MainDocumentPart main = package.MainDocumentPart!;
            Style style = main.StyleDefinitionsPart!.Styles!.Elements<Style>().Single(x => x.StyleId == "Heading1");
            style.StyleParagraphProperties ??= new StyleParagraphProperties();
            style.StyleParagraphProperties.NumberingProperties = new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 });
            main.StyleDefinitionsPart.Styles.Save();
            NumberingDefinitionsPart part = main.NumberingDefinitionsPart ?? main.AddNewPart<NumberingDefinitionsPart>();
            part.Numbering = new Numbering(
                new AbstractNum(new Level(new StartNumberingValue { Val = 1 }, new NumberingFormat { Val = format }, new LevelText { Val = "%1." }) { LevelIndex = 0 }) { AbstractNumberId = 1 },
                new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 1 });
            part.Numbering.Save();
        }

        [Fact]
        public void Test_MergeRewritesSplitBookmarkFieldInstructions() {
            using WordDocument destination = WordDocument.Create();
            using WordDocument source = WordDocument.Create();
            destination.AddParagraph("Destination").AddBookmark("MyBookmark");
            source.AddParagraph("Source").AddBookmark("MyBookmark");
            var field = new Paragraph(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" REF MyBook") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldCode("mark ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("old result")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            WordPartXml.EditBody(source, body => body.InsertBefore(field, body.Elements<SectionProperties>().Last()));
            destination.AppendDocument(source);
            string newName = WordPartXml.Body(destination).Descendants<BookmarkStart>().Last().Name!.Value!;
            Assert.NotEqual("MyBookmark", newName);
            string instruction = string.Concat(WordPartXml.Body(destination).Descendants<FieldCode>().Select(x => x.Text));
            Assert.Contains(newName, instruction);
        }

        [Fact]
        public void Test_MergeWithoutStoriesDoesNotCreateEmptyParts() {
            using WordDocument destination = WordDocument.Create();
            using WordDocument source = WordDocument.Create();
            destination.AddParagraph("Destination");
            source.AddParagraph("Source");
            destination.AppendDocument(source);
            destination.AppendDocument(source);
            Assert.Empty(WordPartXml.Headers(destination));
            Assert.Empty(WordPartXml.Footers(destination));
            AssertMergedDocumentIsValid(destination);
        }

        [Fact]
        public void Test_MergeSourceWithoutHeaderDoesNotInheritDestinationHeader() {
            using WordDocument destination = WordDocument.Create();
            using WordDocument source = WordDocument.Create();
            destination.AddParagraph("Destination");
            source.AddParagraph("Source");
            string headerId = WordPartXml.AddHeader(destination, new Header(new Paragraph(new Run(new Text("Destination header")))));
            WordPartXml.EditSectionProperties(destination.Sections.Last(),
                section => section.PrependChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = headerId }));
            destination.AppendDocument(source);
            SectionProperties sourceSection = WordPartXml.Body(destination).Descendants<SectionProperties>().Skip(1).First();
            Assert.True(sourceSection.Elements<HeaderReference>().Any(x => x.Type?.Value == HeaderFooterValues.Default), string.Join("\n", WordPartXml.Body(destination).Descendants<SectionProperties>().Select(x => x.OuterXml)));
            HeaderReference sourceHeader = Assert.Single(sourceSection.Elements<HeaderReference>(), x => x.Type?.Value == HeaderFooterValues.Default);
            Header copiedHeader = WordPartXml.PartById(destination, sourceHeader.Id!.Value!, xml => new Header(xml))!;
            Assert.DoesNotContain("Destination header", copiedHeader.InnerText);
            AssertMergedDocumentIsValid(destination);
        }

        [Fact]
        public void Test_MergeAddsBoundaryWhenDestinationHasNoSectionProperties() {
            using WordDocument destination = WordDocument.Create();
            using WordDocument source = WordDocument.Create();
            destination.AddParagraph("Destination");
            source.AddParagraph("Source");
            WordPartXml.EditBody(destination, body => body.Elements<SectionProperties>().Last().Remove());
            source.Sections[0].PageSetup.Orientation = OfficePageOrientation.Landscape;
            destination.AppendDocument(source);
            Assert.NotNull(WordPartXml.Body(destination).Descendants<ParagraphProperties>().FirstOrDefault(x => x.SectionProperties != null));
            Assert.Equal(2, destination.Sections.Count);
        }

        [Fact]
        public void Test_MergeByDefaultCopiesClashingHeadingUnderNewId() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeKeepDifferentBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeKeepDifferentSource.docx");
            CreateHeadingDocument(destinationPath, "Destination heading", "FF0000");
            CreateHeadingDocument(sourcePath, "Source heading", "0000FF");

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source);
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                var styles = WordPartXml.Styles(merged).Elements<Style>().ToList();
                Style original = styles.Single(_ => _.StyleId == "Heading1");
                Style copy = styles.Single(_ => _.StyleId == "Heading1_0");

                Assert.Equal("FF0000", original.StyleRunProperties!.Color!.Val!.Value);
                Assert.Equal("0000FF", copy.StyleRunProperties!.Color!.Val!.Value);
                Assert.Equal(original.StyleName!.Val!.Value + "_0", copy.StyleName!.Val!.Value);
                Assert.Contains(styles, _ => _.StyleId == copy.BasedOn?.Val?.Value);
                Assert.Single(styles, _ => _.StyleName?.Val?.Value == original.StyleName!.Val!.Value);

                Assert.Equal("Heading1", merged.Paragraphs.Single(_ => _.Text == "Destination heading").StyleId);
                Assert.Equal("Heading1_0", merged.Paragraphs.Single(_ => _.Text == "Source heading").StyleId);
                AssertMergedDocumentIsValid(merged);
            }
        }

        [Fact]
        public void Test_MergeRenameSharesIdenticalStyles() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeKeepDifferentSameBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeKeepDifferentSameSource.docx");
            CreateHeadingDocument(destinationPath, "Destination heading", "FF0000");
            CreateHeadingDocument(sourcePath, "Source heading", "FF0000");

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = WordStyleConflictMode.Rename });
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                var styles = WordPartXml.Styles(merged).Elements<Style>().ToList();
                Assert.DoesNotContain(styles, _ => _.StyleId?.Value?.EndsWith("_0", StringComparison.Ordinal) == true);
                Assert.Equal("Heading1", merged.Paragraphs.Single(_ => _.Text == "Source heading").StyleId);
            }
        }

        [Theory]
        [InlineData(WordStyleConflictMode.KeepTarget, "FF0000", "FF0000", "Heading1")]
        [InlineData(WordStyleConflictMode.Overwrite, "0000FF", "0000FF", "Heading1")]
        public void Test_MergeResolvesClashingStyleByConflictMode(WordStyleConflictMode mode, string destinationColor, string sourceColor, string sourceStyleId) {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeConflictBase" + mode + ".docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeConflictSource" + mode + ".docx");
            CreateHeadingDocument(destinationPath, "Destination heading", "FF0000");
            CreateHeadingDocument(sourcePath, "Source heading", "0000FF");

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source, new WordDocumentMergeOptions { StyleConflictMode = mode });
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                var styles = WordPartXml.Styles(merged).Elements<Style>().ToList();
                string ColorOf(string text) => styles.Single(_ => _.StyleId == merged.Paragraphs.Single(p => p.Text == text).StyleId)
                    .StyleRunProperties!.Color!.Val!.Value!;

                Assert.Equal("Heading1", merged.Paragraphs.Single(_ => _.Text == "Destination heading").StyleId);
                Assert.Equal(sourceStyleId, merged.Paragraphs.Single(_ => _.Text == "Source heading").StyleId);
                Assert.Equal(destinationColor, ColorOf("Destination heading"));
                Assert.Equal(sourceColor, ColorOf("Source heading"));
                Assert.Single(styles, _ => _.StyleId == "Heading1");
                AssertMergedDocumentIsValid(merged);
            }
        }

        [Fact]
        public void Test_MergeKeepsPageSetupPerSection() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeSectionsBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeSectionsSource.docx");

            using (var document = WordDocument.Create(destinationPath)) {
                document.AddParagraph("Portrait content");
                document.Save();
            }

            using (var document = WordDocument.Create(sourcePath)) {
                document.Sections[0].PageSetup.Orientation = OfficePageOrientation.Landscape;
                document.AddParagraph("Landscape content");
                document.Save();
            }

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source);
                Assert.Equal(2, destination.Sections.Count);
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                Body body = WordPartXml.Body(merged);
                Assert.IsType<SectionProperties>(body.LastChild);
                Assert.Single(body.Elements<SectionProperties>());
                Assert.Equal(2, merged.Sections.Count);
                Assert.Equal(OfficePageOrientation.Portrait, merged.Sections[0].PageSetup.Size.Orientation);
                Assert.Equal(OfficePageOrientation.Landscape, merged.Sections[1].PageSetup.Size.Orientation);
                Assert.Contains(merged.Sections[0].Paragraphs, _ => _.Text == "Portrait content");
                Assert.Contains(merged.Sections[1].Paragraphs, _ => _.Text == "Landscape content");
                AssertMergedDocumentIsValid(merged);
            }
        }

        [Fact]
        public void Test_MergeUseDestinationSectionsKeepsDestinationPageSetup() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeDestinationSectionsBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeDestinationSectionsSource.docx");

            using (var document = WordDocument.Create(destinationPath)) {
                document.AddParagraph("Portrait content");
                document.Save();
            }

            using (var document = WordDocument.Create(sourcePath)) {
                document.Sections[0].PageSetup.Orientation = OfficePageOrientation.Landscape;
                document.AddParagraph("First source section");
                document.AddSection();
                document.AddParagraph("Second source section");
                document.Save();
            }

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source, new WordDocumentMergeOptions { SectionMode = WordMergeSectionMode.UseDestinationSections });
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                Body body = WordPartXml.Body(merged);
                Assert.IsType<SectionProperties>(body.LastChild);
                Assert.Single(body.Descendants<SectionProperties>());
                Assert.Single(merged.Sections);
                Assert.Equal(OfficePageOrientation.Portrait, merged.Sections[0].PageSetup.Size.Orientation);
                Assert.Equal(new[] { "Portrait content", "First source section", "Second source section" },
                    merged.Paragraphs.Where(_ => !string.IsNullOrEmpty(_.Text)).Select(_ => _.Text).ToArray());
            }
        }

        [Fact]
        public void Test_MergeCarriesCommentsFootnotesAndEndnotes() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeStoriesBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeStoriesSource.docx");

            using (var document = WordDocument.Create(destinationPath)) {
                document.AddParagraph("Destination text").AddComment("Dest", "D", "Destination comment");
                document.AddParagraph("Destination note").AddFootNote("Destination footnote");
                document.Save();
            }

            using (var document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Source text").AddComment("Source", "S", "Source comment");
                document.Comments.Single(_ => _.Text == "Source comment").AddReply("Reviewer", "R", "Source reply");
                document.AddParagraph("Source note").AddFootNote("Source footnote");
                document.AddParagraph("Source end").AddEndNote("Source endnote");
                document.Save();
            }

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source);
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                Body body = WordPartXml.Body(merged);

                var comments = WordPartXml.Comments(merged)!.Elements<Comment>().ToList();
                Assert.Equal(3, comments.Count);
                Assert.Equal(comments.Count, comments.Select(_ => _.Id!.Value).Distinct().Count());
                foreach (CommentReference reference in body.Descendants<CommentReference>()) {
                    Assert.Contains(comments, _ => _.Id!.Value == reference.Id!.Value);
                }

                Assert.Contains(merged.Comments, _ => _.Text == "Destination comment");
                WordComment sourceComment = merged.Comments.Single(_ => _.Text == "Source comment");
                WordComment reply = merged.Comments.Single(_ => _.Text == "Source reply");
                Assert.Equal(sourceComment.ParaId, reply.ParentComment?.ParaId);

                var footnotes = WordPartXml.Footnotes(merged)!.Elements<Footnote>().ToList();
                var footnoteReferences = body.Descendants<FootnoteReference>().ToList();
                Assert.Equal(2, footnoteReferences.Count);
                Assert.Equal(2, footnoteReferences.Select(_ => _.Id!.Value).Distinct().Count());
                Assert.Contains("Source footnote", footnotes.Single(_ => _.Id!.Value == footnoteReferences[1].Id!.Value).InnerText);

                EndnoteReference endnoteReference = Assert.Single(body.Descendants<EndnoteReference>());
                Assert.Contains("Source endnote", WordPartXml.Endnotes(merged)!.Elements<Endnote>().Single(_ => _.Id!.Value == endnoteReference.Id!.Value).InnerText);
                AssertMergedDocumentIsValid(merged);
            }
        }

        [Fact]
        public void Test_MergeRenumbersDrawingAndBookmarkIds() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeIdsBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeIdsSource.docx");
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

            foreach (var (path, text) in new[] { (destinationPath, "Destination"), (sourcePath, "Source") }) {
                using var document = WordDocument.Create(path);
                document.AddParagraph(text + " intro").AddBookmark("Intro");
                document.AddParagraph(text + " image").AddImage(imagePath, OfficeLength.Pixels(32), OfficeLength.Pixels(32));
                document.AddParagraph("Jump").AddHyperLink(text + " link", "Intro");
                document.AddParagraph(text + " list").AddFootNote(text + " footnote");
                document.Save();
            }

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source);
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                Body body = WordPartXml.Body(merged);
                var drawingIds = body.Descendants<DW.DocProperties>().Select(_ => _.Id!.Value).ToList();
                Assert.Equal(2, drawingIds.Count);
                Assert.Equal(drawingIds.Count, drawingIds.Distinct().Count());

                var bookmarks = body.Descendants<BookmarkStart>().ToList();
                Assert.Equal(bookmarks.Count, bookmarks.Select(_ => _.Id!.Value).Distinct().Count());
                Assert.Equal(bookmarks.Count, bookmarks.Select(_ => _.Name!.Value).Distinct(StringComparer.OrdinalIgnoreCase).Count());
                foreach (BookmarkEnd end in body.Descendants<BookmarkEnd>()) {
                    Assert.Contains(bookmarks, _ => _.Id!.Value == end.Id!.Value);
                }

                BookmarkStart renamed = bookmarks.Single(_ => _.Name == "Intro_1");
                Assert.Contains("Source intro", ((Paragraph)renamed.Parent!).InnerText);
                Hyperlink sourceLink = body.Descendants<Hyperlink>().Single(_ => _.InnerText == "Source link");
                Assert.Equal("Intro_1", sourceLink.Anchor!.Value);
                Assert.Equal("Intro", body.Descendants<Hyperlink>().Single(_ => _.InnerText == "Destination link").Anchor!.Value);
                AssertMergedDocumentIsValid(merged);
            }
        }

        [Fact]
        public void Test_MergeKeepsNumberingSchemaOrder() {
            var destinationPath = Path.Combine(_directoryWithFiles, "MergeNumberingOrderBase.docx");
            var sourcePath = Path.Combine(_directoryWithFiles, "MergeNumberingOrderSource.docx");

            foreach (string path in new[] { destinationPath, sourcePath }) {
                using var document = WordDocument.Create(path);
                var list = document.AddList(WordListStyle.Numbered);
                list.AddItem("One");
                list.AddItem("Two");
                document.Save();
            }

            using (var destination = WordDocument.Load(destinationPath))
            using (var source = WordDocument.Load(sourcePath)) {
                destination.AppendDocument(source);
                destination.Save();
            }

            using (var merged = WordDocument.Load(destinationPath)) {
                Numbering numbering = WordPartXml.Numbering(merged)!;
                var children = numbering.ChildElements.ToList();
                int lastAbstract = children.FindLastIndex(_ => _ is AbstractNum);
                int firstInstance = children.FindIndex(_ => _ is NumberingInstance);
                Assert.True(lastAbstract < firstInstance, "Every w:abstractNum must precede the first w:num.");
                var abstractIds = numbering.Elements<AbstractNum>().Select(_ => _.AbstractNumberId!.Value).ToList();
                Assert.Equal(abstractIds.Count, abstractIds.Distinct().Count());
                var nsids = numbering.Elements<AbstractNum>().Select(_ => _.Nsid?.Val?.Value).Where(_ => _ != null).ToList();
                Assert.Equal(nsids.Count, nsids.Distinct().Count());
                AssertMergedDocumentIsValid(merged);
            }
        }

        private static void CreateHeadingDocument(string path, string headingText, string color) {
            using (var document = WordDocument.Create(path)) {
                document.AddParagraph(headingText).Style = WordParagraphStyles.Heading1;
                document.AddParagraph("Body text under " + headingText);
                document.Save();
            }

            using (var document = WordDocument.Load(path)) {
                WordPartXml.EditStyles(document, styles => {
                    Style heading = styles.Elements<Style>().Single(_ => _.StyleId == "Heading1");
                    heading.StyleRunProperties ??= new StyleRunProperties();
                    heading.StyleRunProperties.Color = new Color { Val = color };
                });
                document.Save();
            }
        }

        private static void AssertMergedDocumentIsValid(WordDocument document) {
            using var current = new MemoryStream(document.ToBytes(), writable: false);
            using WordprocessingDocument package = WordprocessingDocument.Open(current, false);
            var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(package).ToList();
            Assert.True(errors.Count == 0, string.Join(Environment.NewLine, errors.Select(_ => _.Id + ": " + _.Description + " @ " + _.Path?.XPath + " in " + _.Part?.Uri)));
        }
    }
}
