using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Pdf;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Renders_Linked_Heading_As_Heading_Link() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeLinkedHeading.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeLinkedHeading.pdf");
            const string linkUri = "https://evotec.xyz/native-heading";

            using (WordDocument document = WordDocument.Create(docPath)) {
                WordParagraph heading = document.AddParagraph();
                heading.Style(WordParagraphStyles.Heading1);
                heading.AddHyperlink("Native linked heading", new System.Uri(linkUri), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Native heading metadata" });
                document.AddParagraph("Native body after linked heading");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });

            Assert.Contains(logical.Headings, heading => heading.Text == "Native linked heading");
            PdfLogicalLinkAnnotation link = Assert.Single(logical.GetLinksByUri(linkUri));
            Assert.Equal("Native heading metadata", link.Contents);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Renders_Bookmark_Linked_Heading_As_Internal_Heading_Link() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeBookmarkLinkedHeading.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeBookmarkLinkedHeading.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddParagraph("Native heading bookmark target").AddBookmark("NativeHeadingTarget");
                WordParagraph heading = document.AddParagraph();
                heading.Style(WordParagraphStyles.Heading1);
                heading.AddBookmarkLink("Native bookmark linked heading", "NativeHeadingTarget", new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Native bookmark heading metadata" });
                document.AddParagraph("Native body after bookmark linked heading");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });

            Assert.Contains(logical.Headings, heading => heading.Text == "Native bookmark linked heading");
            Assert.Contains(PdfDocument.Load(bytes).Inspect().NamedDestinations, destination => destination.Name == "NativeHeadingTarget");
            PdfLogicalLinkAnnotation link = Assert.Single(logical.GetLinksByDestinationName("NativeHeadingTarget"));
            Assert.True(link.IsNamedDestinationLink);
            Assert.Equal("Native bookmark heading metadata", link.Contents);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Skips_Whitespace_Only_Headings() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeWhitespaceHeading.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeWhitespaceHeading.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddParagraph(" \t\r\n ").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Native body after whitespace heading");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });

            Assert.Empty(logical.Headings);
            using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            Assert.Contains("Native body after whitespace heading", text);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Renders_Bookmarked_Run_Only_Heading() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeBookmarkedRunOnlyHeading.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeBookmarkedRunOnlyHeading.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                WordPartXml.EditBody(document, body => body.Append(new Paragraph(
                    new ParagraphProperties(new ParagraphStyleId { Val = "Heading1" }),
                    new BookmarkStart { Id = "42", Name = "_TocNativeRunOnlyHeading" },
                    new Run(new Text("Native bookmarked run-only heading")),
                    new BookmarkEnd { Id = "42" })));
                document.AddParagraph("Native body after bookmarked run-only heading");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });

            Assert.Contains(logical.Headings, heading => heading.Text == "Native bookmarked run-only heading");
            using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
            string text = string.Concat(pdf.GetPages().Select(page => page.Text));
            Assert.Contains("Native bookmarked run-only heading", text);
            Assert.Contains("Native body after bookmarked run-only heading", text);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Preserves_Paragraph_Link_Metadata() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeParagraphLinkMetadata.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeParagraphLinkMetadata.pdf");
            const string linkUri = "https://evotec.xyz/native-paragraph-link";

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddParagraph("Native paragraph bookmark target").AddBookmark("NativeParagraphTarget");
                WordParagraph external = document.AddParagraph();
                external.AddHyperlink("Native paragraph external link", new System.Uri(linkUri), new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Native paragraph external metadata" });
                WordParagraph internalLink = document.AddParagraph();
                internalLink.AddBookmarkLink("Native paragraph bookmark link", "NativeParagraphTarget", new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Native paragraph bookmark metadata" });

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });

            var externalLinks = logical.GetLinksByUri(linkUri).ToList();
            Assert.NotEmpty(externalLinks);
            Assert.All(externalLinks, link => Assert.Equal("Native paragraph external metadata", link.Contents));
            Assert.Contains(PdfDocument.Load(bytes).Inspect().NamedDestinations, destination => destination.Name == "NativeParagraphTarget");
            var bookmarkLinks = logical.GetLinksByDestinationName("NativeParagraphTarget").ToList();
            Assert.NotEmpty(bookmarkLinks);
            Assert.All(bookmarkLinks, link => {
                Assert.True(link.IsNamedDestinationLink);
                Assert.Equal("Native paragraph bookmark metadata", link.Contents);
            });
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Renders_TableOfContents_With_Heading_Entries() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableOfContents.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableOfContents.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddTableOfContent();
                document.AddParagraph("Native TOC first heading").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Native TOC first body");
                document.AddPageBreak();
                document.AddParagraph("Native TOC second heading").Style(WordParagraphStyles.Heading2);
                document.AddParagraph("Native TOC second body");

                // Export before saving: saving writes the TOC entries and their _Toc
                // heading bookmarks, which then name the PDF destinations instead.
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
                document.Save();
            }

            Assert.True(File.Exists(pdfPath));
            byte[] bytes = File.ReadAllBytes(pdfPath);
            using (PdfPigDocument pdf = PdfPigDocument.Open(bytes)) {
                string allText = string.Concat(pdf.GetPages().Select(page => page.Text));

                Assert.Contains("Table of Contents", allText);
                Assert.True(CountOccurrences(allText, "Native TOC first heading") >= 2, "Expected the first heading in the TOC and again in body content.");
                Assert.True(CountOccurrences(allText, "Native TOC second heading") >= 2, "Expected the second heading in the TOC and again in body content.");
                Assert.True(allText.IndexOf("Native TOC first heading", StringComparison.Ordinal) < allText.LastIndexOf("Native TOC first heading", StringComparison.Ordinal));
                Assert.True(allText.IndexOf("Native TOC second heading", StringComparison.Ordinal) < allText.LastIndexOf("Native TOC second heading", StringComparison.Ordinal));
            }

            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });
            const string firstDestination = "officeimo-heading-native-toc-first-heading";
            const string secondDestination = "officeimo-heading-native-toc-second-heading";

            IReadOnlyList<PdfNamedDestination> destinations = PdfDocument.Load(bytes).Inspect().NamedDestinations;
            Assert.Contains(destinations, destination => destination.Name == firstDestination);
            Assert.Contains(destinations, destination => destination.Name == secondDestination);
            var firstTocLinks = logical.GetLinksByDestinationName(firstDestination).ToList();
            var secondTocLinks = logical.GetLinksByDestinationName(secondDestination).ToList();
            Assert.NotEmpty(firstTocLinks);
            Assert.NotEmpty(secondTocLinks);
            Assert.All(firstTocLinks, link => Assert.Equal("Table of contents: Native TOC first heading", link.Contents));
            Assert.All(secondTocLinks, link => Assert.Equal("Table of contents: Native TOC second heading", link.Contents));
        }

        [Fact]
        public void NativeHeadingDestinationNames_TrackSuffixes_ForRepeatedHeadings() {
            MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeHeadingDestinationName", BindingFlags.NonPublic | BindingFlags.Static)!;
            var used = new HashSet<string>(StringComparer.Ordinal);
            var nextSuffixByBaseName = new Dictionary<string, int>(StringComparer.Ordinal);
            const string headingText = "Repeated native heading";
            const string baseDestination = "officeimo-heading-repeated-native-heading";

            for (int index = 1; index <= 256; index++) {
                string destinationName = (string)method.Invoke(null, new object[] {
                    headingText,
                    index,
                    used,
                    nextSuffixByBaseName
                })!;

                string expectedName = index == 1
                    ? baseDestination
                    : baseDestination + "-" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
                Assert.Equal(expectedName, destinationName);
                used.Add(destinationName);
            }

            Assert.Equal(257, nextSuffixByBaseName[baseDestination]);

            used.Add(baseDestination + "-257");
            string skippedCollision = (string)method.Invoke(null, new object[] {
                headingText,
                257,
                used,
                nextSuffixByBaseName
            })!;

            Assert.Equal(baseDestination + "-258", skippedCollision);
            Assert.Equal(259, nextSuffixByBaseName[baseDestination]);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_TableOfContents_Accounts_For_Section_Page_Starts() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeTableOfContentsSections.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeTableOfContentsSections.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddTableOfContent();
                document.AddParagraph("Native TOC first section heading").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Native TOC first section body");
                WordSection secondSection = document.AddSection();
                secondSection.AddParagraph("Native TOC second section heading").Style(WordParagraphStyles.Heading1);
                secondSection.AddParagraph("Native TOC second section body");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            using PdfPigDocument pdf = PdfPigDocument.Open(pdfPath);
            Assert.True(pdf.NumberOfPages >= 2, "Expected the second Word section to start on a new PDF page.");
            string secondPageText = pdf.GetPage(2).Text;
            Assert.Contains("Native TOC second section heading", secondPageText);
            string contents = OfficeIMO.Pdf.PdfDocument.Load(File.ReadAllBytes(pdfPath)).Reader.TextByPage()[0];
            Assert.Matches(@"Native TOC second section heading[\s.]*2\b", contents);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Creates_Pdf_Outlines_From_Word_Headings() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeadingOutlines.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeHeadingOutlines.pdf");

            using (WordDocument document = WordDocument.Create(docPath)) {
                document.AddParagraph("Native outline root").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Native outline body");
                document.AddParagraph("Native outline child").Style(WordParagraphStyles.Heading2);
                document.AddParagraph("Native outline child body");
                document.AddPageBreak();
                document.AddParagraph("Native outline appendix").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Native appendix body");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentInfo info = PdfInspector.Inspect(bytes);

            Assert.Equal(2, info.Bookmarks.Count);
            Assert.Equal("Native outline root", info.Bookmarks[0].Title);
            Assert.Equal(1, info.Bookmarks[0].Level);
            Assert.Equal(1, info.Bookmarks[0].PageNumber);

            PdfBookmarkItem child = Assert.Single(info.Bookmarks[0].Children);
            Assert.Equal("Native outline child", child.Title);
            Assert.Equal(2, child.Level);
            Assert.Equal(1, child.PageNumber);

            Assert.Equal("Native outline appendix", info.Bookmarks[1].Title);
            Assert.Equal(1, info.Bookmarks[1].Level);
            Assert.Equal(2, info.Bookmarks[1].PageNumber);
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Renders_Normal_Word_Headings_As_Logical_Headings() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeNormalHeading.docx");
            string pdfPath = Path.Combine(_directoryWithFiles, "PdfNativeNormalHeading.pdf");

            WordParagraph headingParagraph;
            using (WordDocument document = WordDocument.Create(docPath)) {
                headingParagraph = document.AddParagraph("Native normal heading").Style(WordParagraphStyles.Heading1);
                document.AddParagraph("Native body after normal heading");

                document.Save();
                document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                    IncludePageNumbers = false
                });
            }

            byte[] bytes = File.ReadAllBytes(pdfPath);
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(bytes, new PdfTextLayoutOptions {
                ForceSingleColumn = true
            });

            Assert.Contains(logical.Headings, heading => heading.Text == "Native normal heading");
            string rawPdf = PdfOperatorSearchText.From(bytes);
            Assert.DoesNotContain("/Helvetica-Bold", rawPdf, StringComparison.Ordinal);

        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Resolves_Word_Heading_Theme_Fonts() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeHeadingThemeFont.docx");

            using WordDocument document = WordDocument.Create(docPath);
            document.AddParagraph("Native heading theme font").Style(WordParagraphStyles.Heading3);
            // The default theme uses one family for headings and body, so headings follow the minor font.
            WordPartXml.EditTheme(document, theme => theme.ThemeElements!.FontScheme!
                .MinorFont!.LatinFont!.Typeface = "Times New Roman");
            using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
                IncludePageNumbers = false,
                PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains("Times", letter.FontName, StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Maps_Missing_Heading_Font_To_Mapped_Standard_Fallback() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeMissingHeadingFontFallback.docx");

            using WordDocument document = WordDocument.Create(docPath);
            document.AddParagraph("Native mapped heading font fallback").Style(WordParagraphStyles.Heading1);

            WordPartXml.EditStyles(document, styles => {
                Style headingStyle = styles
                    .Elements<Style>()
                    .First(style => style.StyleId == "Heading1");
                StyleRunProperties runProperties = headingStyle.GetFirstChild<StyleRunProperties>() ?? headingStyle.AppendChild(new StyleRunProperties());
                runProperties.RemoveAllChildren<RunFonts>();
                runProperties.AppendChild(new RunFonts { Ascii = "sans-serif", HighAnsi = "sans-serif" });
            });

            Type nativeFontMapType = typeof(WordPdfConverterExtensions).GetNestedType("NativeFontMap", BindingFlags.NonPublic)!;
            object nativeFontMap = Activator.CreateInstance(nativeFontMapType, nonPublic: true)!;
            MethodInfo registerMethod = typeof(WordPdfConverterExtensions).GetMethod(
                "RegisterNativeThemeStyleFonts",
                BindingFlags.NonPublic | BindingFlags.Static)!;
            var registeredFontSlots = new HashSet<PdfStandardFont> { PdfStandardFont.Helvetica };
            registerMethod.Invoke(null, new object[] {
                document,
                new PdfCreateOptions(),
                registeredFontSlots,
                true,
                nativeFontMap
            });

            object[] args = { "sans-serif", PdfStandardFont.Courier };
            bool mapped = (bool)nativeFontMapType.GetMethod("TryGetFontSlot", BindingFlags.Public | BindingFlags.Instance)!.Invoke(nativeFontMap, args)!;

            Assert.True(mapped);
            Assert.Equal(PdfStandardFont.Helvetica, Assert.IsType<PdfStandardFont>(args[1]));
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Reserves_Theme_Style_Fonts_Before_Text_Fallbacks() {
            string docPath = Path.Combine(_directoryWithFiles, "PdfNativeThemeStyleBeforeFallbacks.docx");

            using WordDocument document = WordDocument.Create(docPath);
            document.AddParagraph("Native theme heading slot").Style(WordParagraphStyles.Heading1);

            WordPartXml.EditStyles(document, styles => {
                Style headingStyle = styles
                    .Elements<Style>()
                    .First(style => style.StyleId == "Heading1");
                StyleRunProperties runProperties = headingStyle.GetFirstChild<StyleRunProperties>() ?? headingStyle.AppendChild(new StyleRunProperties());
                runProperties.RemoveAllChildren<RunFonts>();
                runProperties.AppendChild(new RunFonts { Ascii = "serif", HighAnsi = "serif" });
            });

            Type nativeFontMapType = typeof(WordPdfConverterExtensions).GetNestedType("NativeFontMap", BindingFlags.NonPublic)!;
            object nativeFontMap = Activator.CreateInstance(nativeFontMapType, nonPublic: true)!;
            MethodInfo createOptions = typeof(WordPdfConverterExtensions).GetMethod(
                "CreateNativeOptions",
                BindingFlags.NonPublic | BindingFlags.Static)!;

            var saveOptions = new WordPdfExportOptions {
                PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreateTrustedHost(), TextFallbacks = PdfTextFallbackFeatures.Default }
            };
            PdfCreateOptions pdfOptions = Assert.IsType<PdfCreateOptions>(createOptions.Invoke(null, new object[] {
                document,
                saveOptions,
                nativeFontMap,
                WordDocumentTraversal.BuildListMarkers(document)
            }));

            object[] args = { "serif", PdfStandardFont.Helvetica };
            bool mapped = (bool)nativeFontMapType.GetMethod("TryGetFontSlot", BindingFlags.Public | BindingFlags.Instance)!.Invoke(nativeFontMap, args)!;

            Assert.True(mapped);
            Assert.Equal(PdfStandardFont.TimesRoman, Assert.IsType<PdfStandardFont>(args[1]));
            if (pdfOptions.EmbeddedFontFallbacks != null) {
                Assert.DoesNotContain(PdfStandardFont.TimesRoman, pdfOptions.EmbeddedFontFallbacks.FontSlots);
            }
        }

        [Fact]
        public void SaveAsPdf_OfficeIMOEngine_Uses_Declared_Word_Heading_Formatting() {
            using WordDocument document = WordDocument.Create();
            WordParagraph heading = document.AddParagraph(string.Join(" ", Enumerable.Repeat("Native declared heading formatting", 12)))
                .Style(WordParagraphStyles.Heading1);
            heading.FontSize = global::OfficeIMO.OfficeLength.Points(30);
            heading.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
            heading.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(3D);
            heading.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(36D));
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            var letters = pdf.GetPage(1).Letters;
            Assert.All(letters, letter => Assert.Equal(30D, letter.FontSize, 3));
            double[] baselines = letters.Select(letter => letter.StartBaseLine.Y).Distinct().ToArray();
            Assert.True(baselines.Length >= 3);
            Assert.Equal(36D, baselines[0] - baselines[1], 3);
            Assert.Equal(36D, baselines[1] - baselines[2], 3);
        }
    }
}
