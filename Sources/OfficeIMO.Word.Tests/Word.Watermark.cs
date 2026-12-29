using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using Color = OfficeIMO.OfficeColor;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests {
    public partial class Word {
        private static WordSection GetSection(WordDocument document, int index) {
            Assert.InRange(index, 0, document.Sections.Count - 1);
            return document.Sections[index];
        }

        private static WordPageSetup GetHeaders(WordDocument document, int sectionIndex) {
            var section = GetSection(document, sectionIndex);
            return section.PageSetup;
        }

        private static WordPageSetup GetDocumentHeaders(WordDocument document) {
            return document.PageSetup;
        }

        private static WordHeader GetHeader(WordDocument document, int sectionIndex, HeaderFooterValues type) {
            var headers = GetHeaders(document, sectionIndex);
            if (type == HeaderFooterValues.Default) {
                return Assert.IsType<WordHeader>(headers.GetHeader(OfficeHeaderFooterKind.Default));
            }

            if (type == HeaderFooterValues.First) {
                return Assert.IsType<WordHeader>(headers.GetHeader(OfficeHeaderFooterKind.First));
            }

            if (type == HeaderFooterValues.Even) {
                return Assert.IsType<WordHeader>(headers.GetHeader(OfficeHeaderFooterKind.Even));
            }

            throw new ArgumentOutOfRangeException(nameof(type), type, null);
        }

        private static WordHeader GetHeader(WordDocument document, HeaderFooterValues type) {
            var headers = GetDocumentHeaders(document);
            if (type == HeaderFooterValues.Default) {
                return Assert.IsType<WordHeader>(headers.GetHeader(OfficeHeaderFooterKind.Default));
            }

            if (type == HeaderFooterValues.First) {
                return Assert.IsType<WordHeader>(headers.GetHeader(OfficeHeaderFooterKind.First));
            }

            if (type == HeaderFooterValues.Even) {
                return Assert.IsType<WordHeader>(headers.GetHeader(OfficeHeaderFooterKind.Even));
            }

            throw new ArgumentOutOfRangeException(nameof(type), type, null);
        }

        [Fact]
        public void Test_CreatingWordDocumentWithWatermark() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_CreatingWordDocumentWithWatermark.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Section 0");
                _ = document.PageSetup.Header;
                var firstSection = GetSection(document, 0);
                firstSection.PageSetup.Margins.Type = WordMargin.Normal;

                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = firstHeader.AddWatermark(new WordWatermarkOptions { Text = "Watermark" });

                document.AddSection();
                var secondSection = GetSection(document, 1);
                _ = secondSection.PageSetup.Header;
                secondSection.PageSetup.Margins.Type = WordMargin.Narrow;

                Assert.False(watermark.Stroked);
                Assert.False(watermark.AllowInCell);
                Assert.Equal(315, watermark.Rotation);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(131.95), watermark.Height);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(527.85), watermark.Width);
                Assert.Equal(OfficeColor.Parse("silver"), watermark.Color);
                Assert.Equal(Color.Silver, watermark.Color);
                Assert.Equal("Watermark", watermark.Text);

                var secondHeader = GetHeader(document, 1, HeaderFooterValues.Default);
                secondHeader.AddWatermark(new WordWatermarkOptions { Text = "Draft" });

                document.Settings.BackgroundColor(Color.Azure);

                Assert.Equal(2, document.Watermarks.Count);

                var documentDefaultHeaderWatermarks = GetHeader(document, HeaderFooterValues.Default).Watermarks;
                Assert.Single(documentDefaultHeaderWatermarks);

                Assert.Single(firstHeader.Watermarks);
                Assert.Single(secondHeader.Watermarks);

                document.AddSection();

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var firstSectionWatermark = Assert.Single(firstHeader.Watermarks);
                Assert.Equal(Color.Silver, firstSectionWatermark.Color);
                Assert.Equal(OfficeColor.Parse("silver"), firstSectionWatermark.Color);
                Assert.Equal("Watermark", firstSectionWatermark.Text);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(131.95), firstSectionWatermark.Height);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(527.85), firstSectionWatermark.Width);
                Assert.Equal(315, firstSectionWatermark.Rotation);
                Assert.False(firstSectionWatermark.Stroked);
                Assert.False(firstSectionWatermark.AllowInCell);

                firstSectionWatermark.Stroked = true;

                var thirdSection = GetSection(document, 2);
                _ = thirdSection.PageSetup.Header;
                var thirdHeader = GetHeader(document, 2, HeaderFooterValues.Default);
                var thirdWatermark = thirdHeader.AddWatermark(new WordWatermarkOptions { Text = "Check me" });
                thirdWatermark.Rotation = 180;

                var section2Watermark = Assert.Single(thirdHeader.Watermarks);
                Assert.Equal(Color.Silver, section2Watermark.Color);
                Assert.Equal(OfficeColor.Parse("silver"), section2Watermark.Color);
                Assert.Equal("Check me", section2Watermark.Text);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(131.95), section2Watermark.Height);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(527.85), section2Watermark.Width);
                Assert.Equal(180, section2Watermark.Rotation);
                Assert.False(section2Watermark.Stroked);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var firstSectionWatermark = Assert.Single(firstHeader.Watermarks);
                Assert.Equal(Color.Silver, firstSectionWatermark.Color);
                Assert.Equal(OfficeColor.Parse("silver"), firstSectionWatermark.Color);
                Assert.Equal("Watermark", firstSectionWatermark.Text);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(131.95), firstSectionWatermark.Height);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(527.85), firstSectionWatermark.Width);
                Assert.Equal(315, firstSectionWatermark.Rotation);
                Assert.True(firstSectionWatermark.Stroked);
                Assert.False(firstSectionWatermark.AllowInCell);

                Assert.Equal(3, document.Watermarks.Count);

                var documentDefaultHeaderWatermarks = GetHeader(document, HeaderFooterValues.Default).Watermarks;
                Assert.Single(documentDefaultHeaderWatermarks);

                var secondHeader = GetHeader(document, 1, HeaderFooterValues.Default);
                Assert.Single(secondHeader.Watermarks);

                var thirdHeader = GetHeader(document, 2, HeaderFooterValues.Default);
                Assert.Single(thirdHeader.Watermarks);

                document.Save();
            }
        }

        [Fact]
        public void Test_CreatingWordDocumentWithWatermark2() {
            // this test adding watermark without adding headers/footers first (watermark is added in the header.default)
            string filePath = Path.Combine(_directoryWithFiles, "Test_CreatingWordDocumentWithWatermark2.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Section 0");

                _ = document.PageSetup.Header;
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                firstHeader.AddWatermark(new WordWatermarkOptions { Text = "Watermark" });

                document.AddSection();
                var secondSection = GetSection(document, 1);
                _ = secondSection.PageSetup.Header;
                var secondHeader = GetHeader(document, 1, HeaderFooterValues.Default);
                secondHeader.AddWatermark(new WordWatermarkOptions { Text = "Draft" });
                document.Settings.BackgroundColor(Color.Azure);
                document.AddSection();

                Assert.Equal(2, document.Watermarks.Count);
                var documentDefaultHeaderWatermarks = GetHeader(document, HeaderFooterValues.Default).Watermarks;
                Assert.Single(documentDefaultHeaderWatermarks);
                Assert.Single(firstHeader.Watermarks);
                Assert.Single(secondHeader.Watermarks);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(2, document.Watermarks.Count);
                var documentDefaultHeaderWatermarks = GetHeader(document, HeaderFooterValues.Default).Watermarks;
                Assert.Single(documentDefaultHeaderWatermarks);

                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                Assert.Single(firstHeader.Watermarks);

                var secondHeader = GetHeader(document, 1, HeaderFooterValues.Default);
                Assert.Single(secondHeader.Watermarks);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.Save();
            }
        }


        [Fact]
        public void Test_CreatingWordDocumentWithWatermark3() {
            // this test adding watermark without adding headers/footers first (watermark is added in the header.default)
            string filePath = Path.Combine(_directoryWithFiles, "Test_CreatingWordDocumentWithWatermark2.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Section 0");

                Assert.Empty(document.Watermarks);

                var firstSection = GetSection(document, 0);
                firstSection.AddWatermark(new WordWatermarkOptions { Text = "Confidential" });

                document.AddPageBreak();
                document.AddPageBreak();

                Assert.Single(document.Watermarks);

                var section = document.AddSection();
                section.AddWatermark(new WordWatermarkOptions { Text = "Second Mark" });

                Assert.Equal(2, document.Watermarks.Count);

                document.AddPageBreak();
                document.AddPageBreak();

                var thirdSection = document.AddSection();

                Assert.Equal(2, document.Watermarks.Count);

                thirdSection.AddWatermark(new WordWatermarkOptions { Text = "New" });

                document.AddPageBreak();
                document.AddPageBreak();

                Assert.Equal(3, document.Watermarks.Count);
                Assert.Single(GetSection(document, 0).Watermarks);
                Assert.Single(GetSection(document, 1).Watermarks);
                Assert.Single(GetSection(document, 2).Watermarks);

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Equal(3, document.Watermarks.Count);
                Assert.Single(GetSection(document, 0).Watermarks);
                Assert.Single(GetSection(document, 1).Watermarks);
                Assert.Single(GetSection(document, 2).Watermarks);

                var watermarks = document.Watermarks;
                Assert.NotEmpty(watermarks);
                var watermark = watermarks[0];
                watermark.Remove();

                Assert.Equal(2, document.Watermarks.Count);
                Assert.Empty(GetSection(document, 0).Watermarks);
                Assert.Single(GetSection(document, 1).Watermarks);
                Assert.Single(GetSection(document, 2).Watermarks);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.Save();
            }
        }

        [Fact]
        public void SectionWatermarksShowOnEveryPageOfTheirSectionOnly() {
            using WordDocument document = WordDocument.Create();
            document.PageSetup.Header.AddParagraph("Harbour");
            document.PageSetup.DifferentFirstPage = true;
            document.PageSetup.FirstPageHeader.AddParagraph("Cover");
            document.PageSetup.DifferentOddAndEvenPages = true;
            document.AddParagraph("One");
            WordSection middle = document.AddSection();
            document.AddParagraph("Two");
            WordSection last = document.AddSection();
            last.PageSetup.DifferentFirstPage = false;
            document.AddParagraph("Three");
            middle.PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default);

            WordWatermark first = document.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "DRAFT" });
            Assert.Equal(new[] { 3, 0, 0 }, document.Sections.Select(section => section.Watermarks.Count));
            WordWatermark second = middle.AddWatermark(new WordWatermarkOptions { Text = "FINAL" });
            first.Text = "OLD";
            first.Color = OfficeColor.Red;
            first.Rotation = 0;

            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.All(saved.Sections[0].Watermarks, mark => Assert.Equal(("OLD", "FF0000", 0D), (mark.Text, mark.Color!.Value.ToRgbHex(), mark.Rotation)));
            Assert.Equal(new[] { "OLD", "FINAL", null }, saved.Sections.Select(section => section.ResolveDefaultHeader()!.Watermarks.SingleOrDefault()?.Text));
            Assert.Equal(new[] { "OLD", "FINAL", null }, saved.Sections.Select(section => section.ResolveEvenHeader()!.Watermarks.SingleOrDefault()?.Text));
            Assert.Equal("OLD", Assert.Single(saved.Sections[0].ResolveFirstHeader()!.Watermarks).Text);
            Assert.All(saved.Sections, section => Assert.Contains(section.ResolveDefaultHeader()!.Paragraphs, paragraph => paragraph.Text == "Harbour"));
            Assert.Empty(WordPartXml.Body(saved).Descendants<V.Shape>());
            Assert.Empty(saved.ValidateDocument());

            first.Remove();
            Assert.Empty(document.Sections[0].Watermarks);
            Assert.NotEmpty(middle.Watermarks);
        }

        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        public void AWatermarkLeavesASharedHeaderAndItsLogoAlone(int target) {
            const string logo = "<w:sdt xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:sdtPr/><w:sdtContent><w:p><w:r><w:pict>" +
                "<v:rect id=\"Logo\" style=\"width:50pt;height:20pt\"/></w:pict></w:r><w:r><w:t>Harbour</w:t></w:r></w:p></w:sdtContent></w:sdt>";
            using WordDocument created = WordDocument.Create();
            created.AddParagraph("One");
            WordSection second = created.AddSection();
            created.AddParagraph("Two");
            created.PageSetup.Header.Edit(created, root => root.PrependChild(new SdtBlock(logo)));
            created.PageSetup.Header.AddWatermark(new WordWatermarkOptions { Text = "OLD" });
            HeaderReference reference = WordPartXml.SectionProperties(created.Sections[0]).Elements<HeaderReference>().Single();
            WordPartXml.EditSectionProperties(second, properties => {
                properties.RemoveAllChildren<HeaderReference>();
                properties.PrependChild(reference.CloneNode(true));
            });
            using WordDocument document = WordDocument.Load(new MemoryStream(created.ToBytes()));

            document.Sections[target].AddWatermark(new WordWatermarkOptions { Text = "NEW" });

            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            for (int index = 0; index < 2; index++) {
                WordHeader header = saved.Sections[index].ResolveDefaultHeader()!;
                Assert.Equal(index == target ? "NEW" : "OLD", Assert.Single(WordWatermark.FromPictures(saved, header.StoryRoot)).Text);
                Assert.Single(OfficeIMO.Word.OpenXml.WordXmlNodes.Descendants(header.StoryRoot), node => node.Attribute("id") == "Logo");
            }
            Assert.Empty(saved.ValidateDocument());
        }

        [Fact]
        public void APictureThatCannotBeReadLeavesTheInheritedWatermark() {
            using WordDocument document = WordDocument.Create();
            document.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "DRAFT" });
            WordSection second = document.AddSection();
            string missing = Path.Combine(_directoryWithFiles, "missing-watermark.png");

            Assert.Throws<FileNotFoundException>(() => second.AddWatermark(new WordWatermarkOptions { ImagePath = missing }));
            Assert.ThrowsAny<Exception>(() => second.AddWatermark(new WordWatermarkOptions { ImageBytes = new byte[] { 1, 2, 3 } }));

            WordHeader header = second.ResolveDefaultHeader()!;
            Assert.Equal("DRAFT", Assert.Single(WordWatermark.FromPictures(document, header.StoryRoot)).Text);
            second.AddWatermark(new WordWatermarkOptions { Text = "FINAL" });
            Assert.Equal("FINAL", Assert.Single(WordWatermark.FromPictures(document, second.ResolveDefaultHeader()!.StoryRoot)).Text);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void AWatermarkReplacesTheOneOfAHeaderSharedByAllPagesOfTwoSections() {
            using WordDocument created = WordDocument.Create();
            WordSection second = created.AddSection();
            created.PageSetup.Header.AddWatermark(new WordWatermarkOptions { Text = "OLD" });
            second.PageSetup.DifferentFirstPage = true;
            HeaderReference reference = WordPartXml.SectionProperties(created.Sections[0]).Elements<HeaderReference>().Single();
            WordPartXml.EditSectionProperties(second, properties => {
                properties.RemoveAllChildren<HeaderReference>();
                foreach (HeaderFooterValues type in new[] { HeaderFooterValues.First, HeaderFooterValues.Default })
                    properties.PrependChild(new HeaderReference { Id = reference.Id, Type = type });
            });
            using WordDocument document = WordDocument.Load(new MemoryStream(created.ToBytes()));

            document.Sections[1].AddWatermark(new WordWatermarkOptions { Text = "NEW" });

            string Shown(int section, OfficeHeaderFooterKind type) =>
                Assert.Single(WordWatermark.FromPictures(document, document.Sections[section].PageSetup.GetHeader(type)!.StoryRoot)).Text;
            Assert.Equal(("OLD", "NEW", "NEW"), (Shown(0, OfficeHeaderFooterKind.Default), Shown(1, OfficeHeaderFooterKind.First), Shown(1, OfficeHeaderFooterKind.Default)));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void ANewWatermarkNameSkipsVeryHighNumbers() {
            using WordDocument document = WordDocument.Create();
            WordHeader header = (WordHeader)document.PageSetup.Header;
            foreach (string number in new[] { "1999999999", "2000000000" })
                header.Edit(document, root => root.PrependChild(new Paragraph("<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:r><w:pict>" +
                    "<v:shape id=\"PowerPlusWaterMarkObject" + number + "\" style=\"width:50pt;height:20pt\"><v:textpath string=\"OLD\"/></v:shape></w:pict></w:r></w:p>")));
            using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
            loaded.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "NEW" });
            Assert.Contains(OfficeIMO.Word.OpenXml.WordXmlNodes.Descendants(loaded.Sections[0].ResolveDefaultHeader()!.StoryRoot),
                node => node.Attribute("id") == "PowerPlusWaterMarkObject2000000001");
        }

        [Fact]
        public void EveryWatermarkShapeInADocumentHasItsOwnName() {
            using WordDocument other = WordDocument.Create();
            other.AddParagraph("Other");
            other.Sections[0].AddWatermark(new WordWatermarkOptions { ImagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png") });

            byte[] Build() {
                using WordDocument document = WordDocument.Create();
                document.PageSetup.DifferentFirstPage = true;
                document.PageSetup.DifferentOddAndEvenPages = true;
                document.AddParagraph("One");
                document.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "DRAFT" });
                using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
                WordSection next = loaded.AddSection();
                loaded.AddParagraph("Two");
                next.PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default, false);
                loaded.AppendDocument(other);
                loaded.AppendDocument(other);
                Assert.Empty(loaded.ValidateDocument());
                return loaded.ToBytes();
            }
            static string[] Names(byte[] bytes) {
                using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
                return package.MainDocumentPart!.HeaderParts.SelectMany(part => part.Header!.Descendants<V.Shape>()).Select(shape => shape.Id!.Value!).ToArray();
            }

            string[] names = Names(Build());

            Assert.Equal(6, names.Length);
            Assert.All(names, name => Assert.StartsWith("PowerPlusWaterMarkObject", name));
            Assert.Equal(names.Length, names.Distinct().Count());
            Assert.Equal(names, Names(Build()));
        }

        [Fact]
        public void WatermarksInTheTextOfOlderFilesAreStillListedAndRemoved() {
            using WordDocument created = WordDocument.Create();
            created.AddParagraph("Text");
            created.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "DRAFT" });
            using var stream = new MemoryStream();
            created.Save(stream);
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                Header header = package.MainDocumentPart!.HeaderParts.Select(part => part.Header!).Single(item => item.Descendants<V.Shape>().Any());
                SdtBlock block = header.Elements<SdtBlock>().Single();
                block.Remove();
                Body body = package.MainDocumentPart.Document!.Body!;
                body.InsertBefore(block, body.GetFirstChild<SectionProperties>());
            }

            using WordDocument document = WordDocument.Load(new MemoryStream(stream.ToArray()));
            WordWatermark watermark = Assert.Single(document.Sections[0].Watermarks);
            Assert.Equal("DRAFT", watermark.Text);
            watermark.Text = "FINAL";
            Assert.Equal("FINAL", Assert.Single(document.Watermarks).Text);
            document.Sections[0].RemoveWatermark();
            Assert.Empty(document.Watermarks);
            Assert.Empty(WordPartXml.Body(document).Descendants<V.Shape>());
        }

        [Fact]
        public void Test_RemoveWatermarkFromAllHeaders() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_RemoveWatermarkFromHeaders.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test");
                _ = document.PageSetup.Header;
                document.PageSetup.DifferentFirstPage = true;
                document.PageSetup.DifferentOddAndEvenPages = true;

                var defaultHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.First);
                var evenHeader = GetHeader(document, 0, HeaderFooterValues.Even);

                defaultHeader.AddWatermark(new WordWatermarkOptions { Text = "Default" });
                firstHeader.AddWatermark(new WordWatermarkOptions { Text = "First" });
                evenHeader.AddWatermark(new WordWatermarkOptions { Text = "Even" });

                var sectionWatermarks = GetSection(document, 0).Watermarks;
                Assert.Equal(3, sectionWatermarks.Count);

                foreach (var watermark in sectionWatermarks.ToList()) {
                    watermark.Remove();
                }

                Assert.Empty(GetSection(document, 0).Watermarks);
                Assert.Empty(defaultHeader.Watermarks);
                Assert.Empty(firstHeader.Watermarks);
                Assert.Empty(evenHeader.Watermarks);
            }
        }

        [Fact]
        public void Test_CreatingWordDocumentWithImageWatermark() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_CreatingWordDocumentWithImageWatermark.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test");
                _ = document.PageSetup.Header;
                var imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                firstHeader.AddWatermark(new WordWatermarkOptions { ImagePath = imagePath });
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.True(document.Watermarks.Count == 1);
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                Assert.Single(firstHeader.Watermarks);
            }
        }

        [Fact]
        public void Test_WatermarkImageDimensions() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_WatermarkImageDimensions.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test");
                _ = document.PageSetup.Header;
                var imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = firstHeader.AddWatermark(new WordWatermarkOptions { ImagePath = imagePath });
                Assert.True(watermark.Width > global::OfficeIMO.OfficeLength.Zero);
                Assert.True(watermark.Height > global::OfficeIMO.OfficeLength.Zero);
                watermark.Width = global::OfficeIMO.OfficeLength.Inches(2);
                watermark.Height = global::OfficeIMO.OfficeLength.Millimeters(25.4);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = Assert.Single(firstHeader.Watermarks);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(144), watermark.Width);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(72), watermark.Height);
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                var shape = package.MainDocumentPart!.HeaderParts.SelectMany(part => part.Header!.Descendants<V.Shape>()).Single();
                Assert.Contains("width:144pt", shape.Style!.Value);
                Assert.Contains("height:72pt", shape.Style.Value);
            }
        }

        [Fact]
        public void Test_WatermarkOffsetsAndScale() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_WatermarkOffsetsAndScale.docx");
            var currentCulture = System.Globalization.CultureInfo.CurrentCulture;
            try {
                System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("fr-FR");
                using (WordDocument document = WordDocument.Create(filePath)) {
                    document.AddParagraph("Test");
                    _ = document.PageSetup.Header;
                    var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                    var watermark = firstHeader.AddWatermark(new WordWatermarkOptions {
                        Text = "Offset",
                        HorizontalOffset = global::OfficeIMO.OfficeLength.Millimeters(25.4),
                        VerticalOffset = global::OfficeIMO.OfficeLength.Centimeters(-1.27),
                        Scale = 2.0
                    });
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(72), watermark.HorizontalOffset);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(-36), watermark.VerticalOffset);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(1055.7), watermark.Width);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(263.9), watermark.Height);
                    Assert.Equal(315, watermark.Rotation);
                    document.Save();
                }

                using (WordDocument document = WordDocument.Load(filePath)) {
                    var watermark = Assert.Single(GetHeader(document, 0, HeaderFooterValues.Default).Watermarks);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(72), watermark.HorizontalOffset);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(-36), watermark.VerticalOffset);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(1055.7), watermark.Width);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(263.9), watermark.Height);
                }

                using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                    var header = package.MainDocumentPart!.HeaderParts.Single(part => part.Header!.Descendants<V.Shape>().Any());
                    var shape = Assert.Single(header.Header!.Descendants<V.Shape>());
                    Assert.Contains("width:1055.7pt", shape.Style!.Value);
                    Assert.Contains("height:263.9pt", shape.Style.Value);
                    Assert.Contains("margin-left:72pt", shape.Style.Value);
                    Assert.Contains("margin-top:-36pt", shape.Style.Value);
                    // Native input uses independent VML unit literals, not the public writer.
                    shape.Style = "position:absolute;width:1in;height:25.4mm;margin-left:-2.54cm;margin-top:96px;rotation:90";
                    header.Header.Save();
                }

                using (WordDocument document = WordDocument.Load(filePath)) {
                    var watermark = Assert.Single(GetHeader(document, 0, HeaderFooterValues.Default).Watermarks);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(72), watermark.Width);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(72), watermark.Height);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(-72), watermark.HorizontalOffset);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(72), watermark.VerticalOffset);
                    watermark.Width = null;
                    watermark.Height = null;
                    watermark.HorizontalOffset = null;
                    watermark.VerticalOffset = null;
                    document.Save();
                }

                using (WordDocument document = WordDocument.Load(filePath)) {
                    var watermark = Assert.Single(GetHeader(document, 0, HeaderFooterValues.Default).Watermarks);
                    Assert.Null(watermark.Width);
                    Assert.Null(watermark.Height);
                    Assert.Null(watermark.HorizontalOffset);
                    Assert.Null(watermark.VerticalOffset);
                    watermark.Width = global::OfficeIMO.OfficeLength.Inches(2);
                    watermark.Height = global::OfficeIMO.OfficeLength.Millimeters(12.7);
                    watermark.HorizontalOffset = global::OfficeIMO.OfficeLength.Pixels(-16);
                    watermark.VerticalOffset = global::OfficeIMO.OfficeLength.Points(12.5);
                    document.Save();
                }

                using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                    var shape = package.MainDocumentPart!.HeaderParts.SelectMany(part => part.Header!.Descendants<V.Shape>()).Single();
                    Assert.Contains("width:144pt", shape.Style!.Value);
                    Assert.Contains("height:36pt", shape.Style.Value);
                    Assert.Contains("margin-left:-12pt", shape.Style.Value);
                    Assert.Contains("margin-top:12.5pt", shape.Style.Value);
                    Assert.Contains("rotation:90", shape.Style.Value);
                }
            } finally {
                System.Globalization.CultureInfo.CurrentCulture = currentCulture;
            }
        }

        [Fact]
        public void Test_WatermarkColorSupportsHex() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_WatermarkColorSupportsHex.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = firstHeader.AddWatermark(new WordWatermarkOptions { Text = "Hex" });
                watermark.Color = Color.Red;
                document.Save();
            }

            using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filePath, false)) {
                var fill = wordDoc.MainDocumentPart!.HeaderParts.First().Header!.Descendants<V.Shape>().First().FillColor?.Value;
                Assert.True(fill == "#FF0000");
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var watermarks = document.Watermarks;
                var watermark = Assert.Single(watermarks);
                Assert.True(watermark.Color == OfficeColor.Parse("FF0000"));
                Assert.True(watermark.Color == Color.Red);
            }
        }

        [Fact]
        public void Test_WatermarkColorSupportsUppercaseHexWithHash() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_WatermarkColorSupportsUppercaseHexWithHash.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = firstHeader.AddWatermark(new WordWatermarkOptions { Text = "Upper" });
                watermark.Color = OfficeColor.Parse("#FF00FF");
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var watermarks = document.Watermarks;
                var watermark = Assert.Single(watermarks);
                Assert.Equal(OfficeColor.Parse("FF00FF"), watermark.Color);
                Assert.Equal(Color.Magenta, watermark.Color);
            }
        }

        [Fact]
        public void Test_WatermarkSupportsMultipleColorInputs() {
            string filePath = Path.Combine(_directoryWithFiles, "Test_WatermarkSupportsMultipleColorInputs.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;

                // OfficeIMO colors
                var redHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var red = redHeader.AddWatermark(new WordWatermarkOptions { Text = "Red" });
                red.Color = Color.Red;

                document.AddSection();
                _ = document.Sections[1].PageSetup.Header;
                var greenHeader = GetHeader(document, 1, HeaderFooterValues.Default);
                var green = greenHeader.AddWatermark(new WordWatermarkOptions { Text = "Green" });
                green.Color = Color.Green;

                document.AddSection();
                _ = document.Sections[2].PageSetup.Header;
                var blueHeader = GetHeader(document, 2, HeaderFooterValues.Default);
                var blue = blueHeader.AddWatermark(new WordWatermarkOptions { Text = "Blue" });
                blue.Color = Color.Blue;

                // Hex without '#'
                document.AddSection();
                _ = document.Sections[3].PageSetup.Header;
                var magentaHeader = GetHeader(document, 3, HeaderFooterValues.Default);
                var magenta = magentaHeader.AddWatermark(new WordWatermarkOptions { Text = "Magenta" });
                magenta.Color = OfficeColor.Parse("FF00FF");

                // Hex with '#'
                document.AddSection();
                _ = document.Sections[4].PageSetup.Header;
                var cyanHeader = GetHeader(document, 4, HeaderFooterValues.Default);
                var cyan = cyanHeader.AddWatermark(new WordWatermarkOptions { Text = "Cyan" });
                cyan.Color = OfficeColor.Parse("#00ffff");

                // Named color string
                document.AddSection();
                _ = document.Sections[5].PageSetup.Header;
                var yellowHeader = GetHeader(document, 5, HeaderFooterValues.Default);
                var yellow = yellowHeader.AddWatermark(new WordWatermarkOptions { Text = "Yellow" });
                yellow.Color = OfficeColor.Parse("yellow");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var redHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var redWatermark = Assert.Single(redHeader.Watermarks);
                Assert.Equal(OfficeColor.Parse("FF0000"), redWatermark.Color);
                Assert.Equal(Color.Red, redWatermark.Color);

                var greenHeader = GetHeader(document, 1, HeaderFooterValues.Default);
                var greenWatermark = Assert.Single(greenHeader.Watermarks);
                Assert.Equal(OfficeColor.Parse("008000"), greenWatermark.Color);
                Assert.Equal(Color.Green, greenWatermark.Color);

                var blueHeader = GetHeader(document, 2, HeaderFooterValues.Default);
                var blueWatermark = Assert.Single(blueHeader.Watermarks);
                Assert.Equal(OfficeColor.Parse("0000FF"), blueWatermark.Color);
                Assert.Equal(Color.Blue, blueWatermark.Color);

                var magentaHeader = GetHeader(document, 3, HeaderFooterValues.Default);
                var magentaWatermark = Assert.Single(magentaHeader.Watermarks);
                Assert.Equal(OfficeColor.Parse("FF00FF"), magentaWatermark.Color);
                Assert.Equal(Color.Magenta, magentaWatermark.Color);

                var cyanHeader = GetHeader(document, 4, HeaderFooterValues.Default);
                var cyanWatermark = Assert.Single(cyanHeader.Watermarks);
                Assert.Equal(OfficeColor.Parse("00FFFF"), cyanWatermark.Color);
                Assert.Equal(Color.Cyan, cyanWatermark.Color);

                var yellowHeader = GetHeader(document, 5, HeaderFooterValues.Default);
                var yellowWatermark = Assert.Single(yellowHeader.Watermarks);
                Assert.Equal(OfficeColor.Parse("FFFF00"), yellowWatermark.Color);
                Assert.Equal(Color.Yellow, yellowWatermark.Color);
            }
        }

        [Theory]
        [InlineData("red", "FF0000")]
        [InlineData("#00FF00", "00FF00")]
        [InlineData("0000ff", "0000FF")]
        [InlineData("#ABC", "AABBCC")]
        [InlineData("abc", "AABBCC")]
        public void Test_WatermarkColorRoundTripAndRendering(string input, string expectedHex) {
            string filePath = Path.Combine(_directoryWithFiles, $"Test_WatermarkColorRoundTripAndRendering_{expectedHex}.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = firstHeader.AddWatermark(new WordWatermarkOptions { Text = "Color" });
                watermark.Color = Color.Parse(input);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                var firstHeader = GetHeader(document, 0, HeaderFooterValues.Default);
                var watermark = Assert.Single(firstHeader.Watermarks);
                Assert.Equal(Color.Parse(expectedHex), watermark.Color);
            }

            using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filePath, false)) {
                var headerPart = wordDoc.MainDocumentPart!.HeaderParts.First();
                var shape = headerPart.Header!.Descendants<V.Shape>().First();
                var fill = shape.GetFirstChild<V.Fill>();
                var textPath = shape.GetFirstChild<V.TextPath>();

                Assert.Equal("#" + expectedHex, shape.FillColor?.Value);
                Assert.Equal("#" + expectedHex, fill?.Color);
                // The format allows no color on the text path itself.
                Assert.DoesNotContain(textPath!.GetAttributes(), attribute => attribute.LocalName is "fillcolor" or "strokecolor");
            }
        }

        // WordArt centred behind the text belongs to the control's other content, which removing a watermark would delete.
        [Fact]
        public void Test_ContentControlWithTextAndCentredWordArtIsNoWatermark() {
            using WordDocument document = WordDocument.Create();
            WordHeader header = (WordHeader)document.PageSetup.Header;
            header.Edit(document, root => root.PrependChild(new SdtBlock(
                "<w:sdt xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>Heading</w:t></w:r>" +
                "<w:r><w:pict><v:shape id=\"WordArt1\" style=\"position:absolute;width:50pt;height:50pt;z-index:-1;mso-position-horizontal:center;mso-position-vertical:center\">" +
                "<v:textpath string=\"Decoration\"/></v:shape></w:pict></w:r></w:p></w:sdtContent></w:sdt>")));
            Assert.Empty(header.Watermarks);
        }

        // A logo that a content control keeps in the fallback of a drawing is no watermark, and removing watermarks leaves it.
        [Theory]
        [InlineData("Logo", 0)]
        [InlineData("PowerPlusWaterMarkObject1", 1)]
        public void Test_ContentControlPictureIsAWatermarkOnlyWhenItLooksLikeOne(string shapeId, int expected) {
            using WordDocument document = WordDocument.Create();
            WordHeader header = (WordHeader)document.PageSetup.Header;
            header.Edit(document, root => root.PrependChild(new SdtBlock(
                "<w:sdt xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
                "xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><w:sdtPr/><w:sdtContent><w:p><w:r><mc:AlternateContent>" +
                "<mc:Choice xmlns:none=\"urn:none\" Requires=\"none\"/><mc:Fallback><w:pict><v:shape id=\"" + shapeId + "\" style=\"width:50pt;height:50pt\"><v:imagedata r:id=\"rId1\"/></v:shape></w:pict>" +
                "</mc:Fallback></mc:AlternateContent></w:r></w:p></w:sdtContent></w:sdt>")));
            Assert.Equal(expected, header.Watermarks.Count);
        }
    }
}
