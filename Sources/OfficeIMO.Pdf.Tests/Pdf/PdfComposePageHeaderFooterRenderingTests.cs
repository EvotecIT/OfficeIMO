using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    public partial class PdfDocumentScopePageOptionsTests {
        [Fact]
        public void PdfDocumentCreate_SnapshotsInputOptionsBeforeRendering() {
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(400)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12)
            };

            var doc = PdfDocument.Create(options)
                .Paragraph(p => p.AddText("Options snapshot"));

            options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(612), global::OfficeIMO.OfficeLength.Points(792));
            options.DefaultFontSize = global::OfficeIMO.OfficeLength.Points(30);
            options.DefaultFont = PdfStandardFont.Courier;

            byte[] bytes = doc.ToBytes();

            using (var pdf = PdfPigDocument.Open(new MemoryStream(bytes))) {
                var page = pdf.GetPage(1);
                Assert.InRange(page.Width, 299.0, 301.0);
                Assert.InRange(page.Height, 399.0, 401.0);
                double pointSize = page.Letters.Where(l => !char.IsWhiteSpace(l.Value[0])).Select(l => l.PointSize).First();
                Assert.InRange(pointSize, 11.5, 12.5);
            }
        }

        [Fact]
        public void HeaderText_RendersPageTokensWithSectionLocalPageOptions() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Header(header => header.Alignment(OfficeAlignment.Right).Text("Section A {page}/{pages}"));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("First page content."))));
                });
                c.Page(page => {
                    page.Header(header => header.Alignment(OfficeAlignment.Left).Text("Section B {page}/{pages}"));
                    page.Footer(footer => footer.PageNumber(includeTotal: true));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Second page content."))));
                });
            });

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            Assert.Equal(2, pdf.NumberOfPages);

            string page1Text = Normalize(pdf.GetPage(1).Text);
            string page2Text = Normalize(pdf.GetPage(2).Text);

            Assert.Contains("SectionA1/2", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Firstpagecontent", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("SectionB", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("SectionB2/2", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Secondpagecontent", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("2/2", page2Text, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void DocumentHeaderFooter_ApplyToTopLevelFlowAndComposePagesCanOverride() {
            var doc = PdfDocument.Create()
                .Margin(OfficeInsets.Uniform(global::OfficeIMO.OfficeLength.Inches(0.5)))
                .Header(header => header.Alignment(OfficeAlignment.Left).Text("Document header {page}/{pages}"))
                .Footer(footer => footer.Alignment(OfficeAlignment.Center).Text(text => text.Text("Document footer ").CurrentPage().Text("/").TotalPages()))
                .Paragraph(p => p.AddText("Top flow first."))
                .PageBreak()
                .Paragraph(p => p.AddText("Top flow second."));

            doc.Compose(c => c.Page(page => {
                page.Header(header => header.Alignment(OfficeAlignment.Right).Text("Page header {page}/{pages}"));
                page.Content(content =>
                    content.Item(column =>
                        column.Paragraph(p => p.AddText("Composed body."))));
            }));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            Assert.Equal(3, pdf.NumberOfPages);

            string page1Text = Normalize(pdf.GetPage(1).Text);
            string page2Text = Normalize(pdf.GetPage(2).Text);
            string page3Text = Normalize(pdf.GetPage(3).Text);

            Assert.Contains("Documentheader1/3", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Documentfooter1/3", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Topflowfirst", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Documentheader2/3", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Documentfooter2/3", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Topflowsecond", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Pageheader3/3", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Documentfooter3/3", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Composedbody", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Documentheader", page3Text, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void HeaderTextBuilder_RendersPageTokensAndOverridesFormat() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Header(header => header
                        .Text("Ignored header {page}/{pages}")
                        .Text(text => text.Text("Segment header ").CurrentPage().Text("/").TotalPages()));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Segment header body."))));
                });
            });

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            string pageText = Normalize(pdf.GetPage(1).Text);

            Assert.Contains("Segmentheader1/1", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Ignoredheader", pageText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void HeaderText_RendersLiteralFormatAndOverridesSegmentBuilder() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Header(header => header
                        .Text(text => text.Text("Ignored header ").CurrentPage().Text("/").TotalPages())
                        .Text("Literal header {page}/{pages}"));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Literal header body."))));
                });
            });

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            string pageText = Normalize(pdf.GetPage(1).Text);

            Assert.Contains("Literalheader1/1", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Ignoredheader", pageText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void FooterText_RendersLiteralFormatAndOverridesSegmentBuilder() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Footer(footer => footer
                        .Text(text => text.Text("Ignored footer ").CurrentPage().Text("/").TotalPages())
                        .Text("Literal footer {page}/{pages}"));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Literal footer body."))));
                });
            });

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            string pageText = Normalize(pdf.GetPage(1).Text);

            Assert.Contains("Literalfooter1/1", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Ignoredfooter", pageText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void HeaderFooterTextColor_RendersConfiguredColorsAndResetsFooterAfterBodyText() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Header(header => header
                        .Color(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.1, 0.2, 0.3))
                        .Text("Colored header"));
                    page.Footer(footer => footer
                        .Color(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.2, 0.3, 0.4))
                        .Text(text => text.Text("Colored footer ").CurrentPage().Text("/").TotalPages()));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Colored body.").Color(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9, 0.1, 0.1)))));
                });
            });

            byte[] bytes = doc.ToBytes();
            string rawPdf = PdfTestContentText.ReadDecoded(bytes);
            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            string pageText = Normalize(pdf.GetPage(1).Text);

            Assert.Contains("Coloredheader", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Coloredbody", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Coloredfooter1/1", pageText, StringComparison.OrdinalIgnoreCase);

            int headerColorIndex = rawPdf.IndexOf("0.1 0.2 0.3 rg", StringComparison.Ordinal);
            int bodyColorIndex = rawPdf.IndexOf("0.9 0.1 0.1 rg", StringComparison.Ordinal);
            int footerColorIndex = rawPdf.IndexOf("0.2 0.3 0.4 rg", StringComparison.Ordinal);

            Assert.True(headerColorIndex >= 0, "The header should use its configured text color.");
            Assert.True(bodyColorIndex > headerColorIndex, "The body should be written after the header.");
            Assert.True(footerColorIndex > bodyColorIndex, "The footer should reset fill color after colored body text.");
        }

        [Fact]
        public void HeaderFooterTextColor_DefaultFooterResetsAfterBodyText() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Footer(footer => footer
                        .Text(text => text.Text("Default footer ").CurrentPage().Text("/").TotalPages()));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Green body.").Color(global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.1, 0.7, 0.2)))));
                });
            });

            byte[] bytes = doc.ToBytes();
            string rawPdf = PdfTestContentText.ReadDecoded(bytes);
            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            string pageText = Normalize(pdf.GetPage(1).Text);

            Assert.Contains("Greenbody", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Defaultfooter1/1", pageText, StringComparison.OrdinalIgnoreCase);

            int bodyColorIndex = rawPdf.IndexOf("0.1 0.7 0.2 rg", StringComparison.Ordinal);
            OfficeColor footerColor = PdfTheme.Resolve(OfficeTheme.Default.Footer.Color, OfficeTheme.Default);
            static string Component(byte value) => (value / 255D).ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
            string footerFill = $"{Component(footerColor.R)} {Component(footerColor.G)} {Component(footerColor.B)} rg";
            int footerColorIndex = rawPdf.IndexOf(footerFill, bodyColorIndex + 1, StringComparison.Ordinal);

            Assert.True(bodyColorIndex >= 0, "The body should use its configured text color.");
            Assert.True(footerColorIndex > bodyColorIndex, "The default footer should reset fill color after colored body text.");
        }

        [Fact]
        public void HeaderFooterText_RendersLineBreaksOnSeparateLines() {
            var doc = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(320)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(50), Right = global::OfficeIMO.OfficeLength.Points(50), Top = global::OfficeIMO.OfficeLength.Points(60), Bottom = global::OfficeIMO.OfficeLength.Points(60) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            });

            doc.Compose(c => {
                c.Page(page => {
                    page.Header(header => header.Zones("HeaderLineOne\nHeaderLineTwo", null, "RightLineOne\nRightLineTwo"));
                    page.Footer(footer => footer.Alignment(OfficeAlignment.Center).Text("FooterLineOne\nFooterLineTwo"));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Multiline header footer body."))));
                });
            });

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            var page = pdf.GetPage(1);
            string text = page.Text;

            Assert.Contains("HeaderLineOne", text);
            Assert.Contains("HeaderLineTwo", text);
            Assert.Contains("RightLineOne", text);
            Assert.Contains("RightLineTwo", text);
            Assert.Contains("FooterLineOne", text);
            Assert.Contains("FooterLineTwo", text);

            double firstHeaderY = FindWordStartY(page, "HeaderLineOne");
            double secondHeaderY = FindWordStartY(page, "HeaderLineTwo");
            double firstFooterY = FindWordStartY(page, "FooterLineOne");
            double secondFooterY = FindWordStartY(page, "FooterLineTwo");

            Assert.True(firstHeaderY > secondHeaderY + 5D, $"Expected the second header line below the first. First y: {firstHeaderY:0.##}, second y: {secondHeaderY:0.##}.");
            Assert.True(firstFooterY > secondFooterY + 5D, $"Expected the second footer line below the first. First y: {firstFooterY:0.##}, second y: {secondFooterY:0.##}.");
        }

        [Fact]
        public void HeaderFooterCompose_RendersConfiguredFontsAndSizes() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Header(header => header
                        .StandardFont(PdfStandardFont.HelveticaBold)
                        .FontSize(global::OfficeIMO.OfficeLength.Points(13))
                        .Text("Typography header"));
                    page.Footer(footer => footer
                        .StandardFont(PdfStandardFont.TimesItalic)
                        .FontSize(global::OfficeIMO.OfficeLength.Points(8))
                        .Text(text => text.Text("Typography footer ").CurrentPage().Text("/").TotalPages()));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Typography body."))));
                });
            });

            byte[] bytes = doc.ToBytes();
            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var letters = pdf.GetPage(1).Letters
                .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
                .ToList();

            var headerLetters = letters
                .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))
                .OrderByDescending(group => group.Key)
                .First()
                .ToList();

            var footerLetters = letters
                .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))
                .OrderBy(group => group.Key)
                .First()
                .ToList();

            string headerText = Normalize(string.Concat(headerLetters.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)));
            string footerText = Normalize(string.Concat(footerLetters.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)));

            Assert.Equal("Typographyheader", headerText);
            Assert.Equal("Typographyfooter1/1", footerText);
            Assert.Contains(headerLetters, letter => letter.FontName != null && letter.FontName.Contains("Helvetica-Bold", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(footerLetters, letter => letter.FontName != null && letter.FontName.Contains("Times-Italic", StringComparison.OrdinalIgnoreCase));
            Assert.InRange(headerLetters.Select(letter => letter.PointSize).Average(), 12.5, 13.5);
            Assert.InRange(footerLetters.Select(letter => letter.PointSize).Average(), 7.5, 8.5);
        }

        [Fact]
        public void HeaderFooterCompose_RendersConfiguredOffsets() {
            var doc = PdfDocument.Create();

            doc.Compose(c => {
                c.Page(page => {
                    page.Size(global::OfficeIMO.OfficeLength.Points(612), global::OfficeIMO.OfficeLength.Points(792));
                    page.Margin(global::OfficeIMO.OfficeLength.Points(72));
                    page.Header(header => header
                        .Offset(global::OfficeIMO.OfficeLength.Points(12))
                        .Text("Offset header"));
                    page.Footer(footer => footer
                        .Offset(global::OfficeIMO.OfficeLength.Points(20))
                        .Text(text => text.Text("Offset footer ").CurrentPage().Text("/").TotalPages()));
                    page.Content(content =>
                        content.Item(column =>
                            column.Paragraph(p => p.AddText("Offset body."))));
                });
            });

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            var groups = pdf.GetPage(1).Letters
                .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
                .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 1))
                .Select(group => new {
                    Y = group.Key,
                    Text = Normalize(string.Concat(group.OrderBy(letter => letter.StartBaseLine.X).Select(letter => letter.Value)))
                })
                .ToList();

            var headerLine = Assert.Single(groups, group => group.Text == "Offsetheader");
            var footerLine = Assert.Single(groups, group => group.Text == "Offsetfooter1/1");

            Assert.InRange(headerLine.Y, 731.5, 732.5);
            Assert.InRange(footerLine.Y, 51.5, 52.5);
        }

        [Fact]
        public void HeaderFooterZones_RenderLeftCenterAndRightTextOnOneLine() {
            var doc = PdfDocument.Create(new PdfCreateOptions {
                    DefaultFont = PdfStandardFont.Helvetica,
                    PageSetup = { Header = { StandardFont = PdfStandardFont.Helvetica }, Footer = { StandardFont = PdfStandardFont.Helvetica } }
                })
                .Size(612, 792)
                .Margin(72)
                .Header(header => header.Zones("HeaderLeft", "HeaderCenter {page}/{pages}", "HeaderRight"))
                .Footer(footer => footer.Zones("FooterLeft", "FooterCenter {page}/{pages}", "FooterRight"))
                .Paragraph(p => p.AddText("Zone body."));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            var page = pdf.GetPage(1);
            string pageText = Normalize(page.Text);

            Assert.Contains("HeaderLeft", pageText, StringComparison.Ordinal);
            Assert.Contains("HeaderCenter1/1", pageText, StringComparison.Ordinal);
            Assert.Contains("HeaderRight", pageText, StringComparison.Ordinal);
            Assert.Contains("FooterLeft", pageText, StringComparison.Ordinal);
            Assert.Contains("FooterCenter1/1", pageText, StringComparison.Ordinal);
            Assert.Contains("FooterRight", pageText, StringComparison.Ordinal);

            double headerLeftX = FindWordStartX(page, "HeaderLeft");
            double headerCenterX = FindWordStartX(page, "HeaderCenter");
            double headerRightX = FindWordStartX(page, "HeaderRight");
            double footerLeftX = FindWordStartX(page, "FooterLeft");
            double footerCenterX = FindWordStartX(page, "FooterCenter");
            double footerRightX = FindWordStartX(page, "FooterRight");

            Assert.InRange(headerLeftX, 71.5, 72.5);
            Assert.True(headerCenterX > headerLeftX + 150, $"Expected centered header zone after left zone. Center x: {headerCenterX:0.##}, left x: {headerLeftX:0.##}.");
            Assert.True(headerRightX > headerCenterX + 150, $"Expected right header zone after center zone. Right x: {headerRightX:0.##}, center x: {headerCenterX:0.##}.");
            Assert.InRange(footerLeftX, 71.5, 72.5);
            Assert.True(footerCenterX > footerLeftX + 150, $"Expected centered footer zone after left zone. Center x: {footerCenterX:0.##}, left x: {footerLeftX:0.##}.");
            Assert.True(footerRightX > footerCenterX + 150, $"Expected right footer zone after center zone. Right x: {footerRightX:0.##}, center x: {footerCenterX:0.##}.");
        }

        [Fact]
        public void HeaderFooterZones_AreOverriddenByLaterSingleTextCalls() {
            var doc = PdfDocument.Create()
                .Header(header => header
                    .Zones("Ignored left", "Ignored center", "Ignored right")
                    .Text("Final header {page}/{pages}"))
                .Footer(footer => footer
                    .Zones("Ignored footer left", "Ignored footer center", "Ignored footer right")
                    .Text(text => text.Text("Final footer ").CurrentPage().Text("/").TotalPages()))
                .Paragraph(p => p.AddText("Zone override body."));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            string pageText = Normalize(pdf.GetPage(1).Text);

            Assert.Contains("Finalheader1/1", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Finalfooter1/1", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Ignored", pageText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void HeaderFooterZones_PreserveOverflowAndReportLayoutDiagnostics() {
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Header = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(12) },
                    Footer = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(12) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Size(260, 260)
                .Margin(72)
                .Header(header => header.Zones(
                    "LeftHeaderOverflowMarker",
                    "CenterHeaderOverflowMarker",
                    "RightHeaderOverflowMarker"))
                .Footer(footer => footer.Zones(
                    "LeftFooterOverflowMarker",
                    "CenterFooterOverflowMarker",
                    "RightFooterOverflowMarker"))
                .Paragraph(p => p.AddText("Header footer overflow body."))
                .ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            string pageText = Normalize(pdf.GetPage(1).Text);
            Assert.Contains("LeftHeaderOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("CenterHeaderOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("RightHeaderOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("LeftFooterOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("CenterFooterOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("RightFooterOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" &&
                warning.Source == "Header" &&
                warning.Severity == OfficeDiagnosticSeverity.Information &&
                warning.LayoutDiagnostic?.Kind == PdfLayoutDiagnosticKind.Overflow);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" &&
                warning.Source == "Footer" &&
                warning.Severity == OfficeDiagnosticSeverity.Information &&
                warning.LayoutDiagnostic?.Kind == PdfLayoutDiagnosticKind.Overflow);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-zone-overlap" &&
                warning.Source == "Header");
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-zone-overlap" &&
                warning.Source == "Footer");
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterSingleText_PreservesOverflowWithInformationalDiagnostics() {
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Header = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(12) },
                    Footer = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(12) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Size(260, 260)
                .Margin(72)
                .Header(header => header.Alignment(OfficeAlignment.Center).Text("SingleHeaderOverflowMarker"))
                .Footer(footer => footer.Alignment(OfficeAlignment.Right).Text(text => text.Text("SingleFooterOverflowMarker")))
                .Paragraph(p => p.AddText("Single text overflow body."))
                .ToBytes();

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            string pageText = Normalize(pdf.GetPage(1).Text);
            Assert.Contains("SingleHeaderOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("SingleFooterOverflowMarker", pageText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" &&
                warning.Source == "Header" &&
                warning.Severity == OfficeDiagnosticSeverity.Information);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" &&
                warning.Source == "Footer" &&
                warning.Severity == OfficeDiagnosticSeverity.Information);
            Assert.False(report.HasLoss);
        }

        [Theory]
        [InlineData(false, OfficeAlignment.Left)]
        [InlineData(false, OfficeAlignment.Center)]
        [InlineData(true, OfficeAlignment.Right)]
        public void HeaderFooterTextWiderThanThePageWrapsAwayFromTheBody(bool useZones, OfficeAlignment alignment) {
            string text = string.Join(" ", Enumerable.Range(1, 40).Select(number => $"word{number}")) + " " + new string('x', 200);
            PdfDocument document = PdfDocument.Create();
            document = useZones
                ? document.Header(header => header.Zones(null, null, text)).Footer(footer => footer.Zones(null, null, text))
                : document.Header(header => header.Alignment(alignment).Text(text)).Footer(footer => footer.Alignment(alignment).Text(text));
            byte[] bytes = document.Paragraph(p => p.AddText("Body")).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Fail });

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var page = pdf.GetPage(1);
            var letters = page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
            double body = letters.First(letter => letter.Value == "B").StartBaseLine.Y;
            string expected = text.Replace(" ", string.Empty);
            Assert.Equal(expected, string.Concat(letters.Where(letter => letter.StartBaseLine.Y > body + 1D).Select(letter => letter.Value)));
            Assert.Equal(expected, string.Concat(letters.Where(letter => letter.StartBaseLine.Y < body - 1D).Select(letter => letter.Value)));
            Assert.All(letters, letter => {
                Assert.InRange(letter.StartBaseLine.X, 0D, page.Width);
                Assert.InRange(letter.EndBaseLine.X, 0D, page.Width);
                Assert.InRange(letter.StartBaseLine.Y, 0D, page.Height);
            });
        }

        [Fact]
        public void WrappedFooterTextKeepsAnEmptyFirstLine() {
            Assert.Equal(LongLine("A\n"), LongLine("\n"), 2);

            static double LongLine(string start) {
                byte[] bytes = PdfDocument.Create()
                    .Footer(footer => footer.Zones(start + new string('x', 200), null, null))
                    .Paragraph(p => p.AddText("Body")).ToBytes();
                using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
                return pdf.GetPage(1).Letters.Where(letter => letter.Value == "x").Max(letter => letter.StartBaseLine.Y);
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void HeaderFooterTextBeyondPhysicalPageReportsVerticalClipping(bool useZones) {
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) },
                    Header = { Offset = global::OfficeIMO.OfficeLength.Points(40), FontSize = global::OfficeIMO.OfficeLength.Points(12) },
                    Footer = { Offset = global::OfficeIMO.OfficeLength.Points(40), FontSize = global::OfficeIMO.OfficeLength.Points(12) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            PdfDocument document = PdfDocument.Create(options);
            if (useZones) {
                document
                    .Header(header => header.Zones("HeaderVerticalClip", null, null))
                    .Footer(footer => footer.Zones("FooterVerticalClip", null, null));
            } else {
                document
                    .Header(header => header.Text("HeaderVerticalClip"))
                    .Footer(footer => footer.Text("FooterVerticalClip"));
            }

            byte[] bytes = document
                .Paragraph(paragraph => paragraph.AddText("Vertical clipping diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(bytes);
            PdfConversionWarning[] clippingWarnings = report.Warnings
                .Where(warning => warning.Code == "header-footer-page-bounds-clipped")
                .ToArray();
            Assert.Contains(clippingWarnings, warning =>
                warning.Source == "Header" &&
                (warning.LayoutDiagnostic?.Y?.ToPoints() ?? 0D) + (warning.LayoutDiagnostic?.Height?.ToPoints() ?? 0D) > options.PageSetup.Size.Height.ToPoints() &&
                warning.LayoutDiagnostic?.Height?.ToPoints() > 0D);
            Assert.Contains(clippingWarnings, warning =>
                warning.Source == "Footer" &&
                warning.LayoutDiagnostic?.Y?.ToPoints() < 0D &&
                warning.LayoutDiagnostic?.Height?.ToPoints() > 0D);
            Assert.True(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterRichTextDecorationsUsePaintedVerticalBoundsForClippingDiagnostics() {
            var backgroundReport = new PdfConversionReport();
            var backgroundOptions = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(10), Bottom = global::OfficeIMO.OfficeLength.Points(40) },
                    Header = { Offset = global::OfficeIMO.OfficeLength.Points(1), FontSize = global::OfficeIMO.OfficeLength.Points(12) }
                }
            }.ReportDiagnosticsTo(backgroundReport, "OfficeIMO.Tests");

            byte[] backgroundBytes = PdfDocument.Create(backgroundOptions)
                .Header(header => header.Text(text => text.Run(PdfTextRun.Create(
                    "HeaderBackgroundClip",
                    fontSize: global::OfficeIMO.OfficeLength.Points(12),
                    backgroundColor: global::OfficeIMO.OfficeColor.FromRgb(255, 255, 0)))))
                .Paragraph(paragraph => paragraph.AddText("Header decoration diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            var underlineReport = new PdfConversionReport();
            var underlineOptions = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(1) },
                    Footer = { Offset = global::OfficeIMO.OfficeLength.Points(0), FontSize = global::OfficeIMO.OfficeLength.Points(1) }
                }
            }.ReportDiagnosticsTo(underlineReport, "OfficeIMO.Tests");

            byte[] underlineBytes = PdfDocument.Create(underlineOptions)
                .Footer(footer => footer.Text(text => text.Run(PdfTextRun.Create("FooterUnderlineClip", fontSize: global::OfficeIMO.OfficeLength.Points(1)).Underline())))
                .Paragraph(paragraph => paragraph.AddText("Footer decoration diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(backgroundBytes);
            Assert.Contains(backgroundReport.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Header" &&
                (warning.LayoutDiagnostic?.Y?.ToPoints() ?? 0D) + (warning.LayoutDiagnostic?.Height?.ToPoints() ?? 0D) > backgroundOptions.PageSetup.Size.Height.ToPoints());
            Assert.True(backgroundReport.HasLoss);

            Assert.NotEmpty(underlineBytes);
            Assert.Contains(underlineReport.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Footer" &&
                warning.LayoutDiagnostic?.Y?.ToPoints() < 0D);
            Assert.True(underlineReport.HasLoss);
        }

        [Fact]
        public void HeaderFooterZones_CanConfigureFirstAndEvenPageVariants() {
            var doc = PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Header = { StandardFont = PdfStandardFont.Helvetica }, Footer = { StandardFont = PdfStandardFont.Helvetica } }
                })
                .Header(header => header
                    .Zones("OddLeft {page}/{pages}", "OddCenter", "OddRight")
                    .FirstPageZones("FirstLeft {page}/{pages}", "FirstCenter", "FirstRight")
                    .EvenPagesZones("EvenLeft {page}/{pages}", "EvenCenter", "EvenRight"))
                .Footer(footer => footer
                    .Zones("OddFooterLeft {page}/{pages}", "OddFooterCenter", "OddFooterRight")
                    .FirstPageZones("FirstFooterLeft {page}/{pages}", "FirstFooterCenter", "FirstFooterRight")
                    .EvenPagesZones("EvenFooterLeft {page}/{pages}", "EvenFooterCenter", "EvenFooterRight"))
                .Paragraph(p => p.AddText("First zone variant body."))
                .PageBreak()
                .Paragraph(p => p.AddText("Even zone variant body."))
                .PageBreak()
                .Paragraph(p => p.AddText("Odd zone variant body."));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            Assert.Equal(3, pdf.NumberOfPages);

            string page1Text = Normalize(pdf.GetPage(1).Text);
            string page2Text = Normalize(pdf.GetPage(2).Text);
            string page3Text = Normalize(pdf.GetPage(3).Text);

            Assert.Contains("FirstLeft1/3", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("FirstCenter", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("FirstRight", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("FirstFooterLeft1/3", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("FirstFooterCenter", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("FirstFooterRight", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("OddLeft", page1Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("EvenLeft", page1Text, StringComparison.OrdinalIgnoreCase);

            Assert.Contains("EvenLeft2/3", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("EvenCenter", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("EvenRight", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("EvenFooterLeft2/3", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("EvenFooterCenter", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("EvenFooterRight", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("OddLeft", page2Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("FirstLeft", page2Text, StringComparison.OrdinalIgnoreCase);

            Assert.Contains("OddLeft3/3", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("OddCenter", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("OddRight", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("OddFooterLeft3/3", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("OddFooterCenter", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("OddFooterRight", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("FirstLeft", page3Text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("EvenLeft", page3Text, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void StyledHeaderFooterZones_PreserveFormattingAndPageVariants() {
            byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = { Header = { StandardFont = PdfStandardFont.Helvetica }, Footer = { StandardFont = PdfStandardFont.Helvetica } }
                })
                .Header(header => header
                    .StyledZones(left => left.Run(PdfTextRun.Create("OddStyled", fontSize: global::OfficeIMO.OfficeLength.Points(14)).Bold()), null, null)
                    .FirstPageStyledZones(left => left.Run(PdfTextRun.Create("FirstStyled", fontSize: global::OfficeIMO.OfficeLength.Points(17)).Bold()).Text("-").CurrentPage(), null, null)
                    .EvenPagesStyledZones(left => left.Run(PdfTextRun.Create("EvenStyled", fontSize: global::OfficeIMO.OfficeLength.Points(15)).Italic()).Text("-").CurrentPage(), null, null))
                .Footer(footer => footer
                    .StyledZones(null, null, right => right.Run(PdfTextRun.Create("OddFooter", fontSize: global::OfficeIMO.OfficeLength.Points(13)).Bold()))
                    .FirstPageStyledZones(null, null, right => right.Run(PdfTextRun.Create("FirstFooter", fontSize: global::OfficeIMO.OfficeLength.Points(16)).Bold()))
                    .EvenPagesStyledZones(null, null, right => right.Run(PdfTextRun.Create("EvenFooter", fontSize: global::OfficeIMO.OfficeLength.Points(12)).Italic())))
                .Paragraph(p => p.AddText("First styled-zone page."))
                .PageBreak()
                .Paragraph(p => p.AddText("Even styled-zone page."))
                .PageBreak()
                .Paragraph(p => p.AddText("Odd styled-zone page."))
                .ToBytes();

            PdfReadDocument pdf = PdfReadDocument.Open(bytes);
            PdfTextSpan[] first = pdf.Pages[0].GetTextSpans().ToArray();
            PdfTextSpan[] even = pdf.Pages[1].GetTextSpans().ToArray();
            PdfTextSpan[] odd = pdf.Pages[2].GetTextSpans().ToArray();

            PdfTextSpan firstHeader = Assert.Single(first, span => span.Text == "FirstStyled");
            PdfTextSpan firstFooter = Assert.Single(first, span => span.Text == "FirstFooter");
            Assert.True(firstHeader.Bold);
            Assert.True(firstFooter.Bold);
            Assert.InRange(firstHeader.FontSize, 16.5D, 17.5D);
            Assert.InRange(firstFooter.FontSize, 15.5D, 16.5D);
            Assert.Contains(first, span => span.Text == "1" || span.Text == "-1");

            PdfTextSpan evenHeader = Assert.Single(even, span => span.Text == "EvenStyled");
            PdfTextSpan evenFooter = Assert.Single(even, span => span.Text == "EvenFooter");
            Assert.True(evenHeader.Italic);
            Assert.True(evenFooter.Italic);
            Assert.InRange(evenHeader.FontSize, 14.5D, 15.5D);
            Assert.Contains(even, span => span.Text == "2" || span.Text == "-2");

            PdfTextSpan oddHeader = Assert.Single(odd, span => span.Text == "OddStyled");
            PdfTextSpan oddFooter = Assert.Single(odd, span => span.Text == "OddFooter");
            Assert.True(oddHeader.Bold);
            Assert.True(oddFooter.Bold);
            Assert.InRange(oddHeader.FontSize, 13.5D, 14.5D);
            Assert.DoesNotContain(odd, span => span.Text.Contains("FirstStyled", StringComparison.Ordinal) || span.Text.Contains("EvenStyled", StringComparison.Ordinal));
        }

        [Fact]
        public void HeaderFooterImages_RenderInsideMarginAreasWithoutImplicitFooterText() {
            byte[] png = CreateMinimalRgbPng();
            var doc = PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                    },
                    DefaultFont = PdfStandardFont.Helvetica,
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
                })
                .Header(header => header.Image(png, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(12), new PdfImageStyle { Alignment = OfficeAlignment.Left }).Text("HeaderImageText"))
                .Footer(footer => footer.Image(png, global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(10), new PdfImageStyle { Alignment = OfficeAlignment.Center }))
                .Paragraph(paragraph => paragraph.AddText("Header footer image body"));

            byte[] bytes = doc.ToBytes();
            string rawPdf = PdfTestContentText.ReadDecoded(bytes);

            Assert.Contains("24 0 0 12 30 166 cm", rawPdf);
            Assert.Contains("30 0 0 10 135 22 cm", rawPdf);
            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            string text = pdf.GetPage(1).Text;
            Assert.Contains("HeaderImageText", text);
            Assert.Contains("Header footer image body", text);
            Assert.DoesNotContain("Page 1", text, StringComparison.Ordinal);
        }

        [Fact]
        public void HeaderFooterImages_SharingAnAlignmentFormOneNonOverlappingGroupWithText() {
            byte[] png = CreateMinimalRgbPng();
            var doc = PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) },
                        Header = { FontSize = global::OfficeIMO.OfficeLength.Points(9) }
                    }
                })
                .Header(header => header
                    .Zones(null, "Centered header", null)
                    .Image(png, global::OfficeIMO.OfficeLength.Points(24), global::OfficeIMO.OfficeLength.Points(12), new PdfImageStyle { Alignment = OfficeAlignment.Center }))
                .Paragraph(paragraph => paragraph.AddText("Body"));

            byte[] bytes = doc.ToBytes();
            string rawPdf = PdfTestContentText.ReadDecoded(bytes);
            System.Text.RegularExpressions.Match imagePlacement = System.Text.RegularExpressions.Regex.Match(
                rawPdf,
                @"24 0 0 12 (?<x>-?\d+(?:\.\d+)?) 166 cm",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant);
            Assert.True(imagePlacement.Success, "Expected a centered 24-by-12 header image placement.");
            double imageX = double.Parse(imagePlacement.Groups["x"].Value, System.Globalization.CultureInfo.InvariantCulture);

            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var headerLetters = pdf.GetPage(1).Letters
                .Where(letter => letter.StartBaseLine.Y > 170D)
                .ToList();
            Assert.NotEmpty(headerLetters);

            double textLeft = headerLetters.Min(letter => letter.StartBaseLine.X);
            double textRight = headerLetters.Max(letter => letter.EndBaseLine.X);
            Assert.True(imageX >= textRight + 3.9D, "Aligned header text and images must not overlap.");
            Assert.InRange(Math.Abs((textLeft + imageX + 24D) / 2D - 150D), 0D, 0.1D);
        }

        [Fact]
        public void HeaderFooterImagesAndShapes_PreserveMarginOverflowWithDiagnostics() {
            byte[] png = CreateMinimalRgbPng();
            OfficeShape footerShape = OfficeShape.Rectangle(160, 12);
            footerShape.FillColor = OfficeColor.Blue;
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(80), Right = global::OfficeIMO.OfficeLength.Points(80), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                },
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Image(png, global::OfficeIMO.OfficeLength.Points(150), global::OfficeIMO.OfficeLength.Points(14), new PdfImageStyle { Alignment = OfficeAlignment.Center }))
                .Footer(footer => footer.Shape(footerShape, OfficeAlignment.Right))
                .Paragraph(paragraph => paragraph.AddText("Header footer visual overflow body"))
                .ToBytes();

            string rawPdf = PdfTestContentText.ReadDecoded(bytes);
            Assert.Contains("150 0 0 14 55 174 cm", rawPdf, StringComparison.Ordinal);
            Assert.Contains("20 32 160 12 re", rawPdf, StringComparison.Ordinal);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" &&
                warning.Source == "Header" &&
                warning.Severity == OfficeDiagnosticSeverity.Information &&
                warning.LayoutDiagnostic?.Kind == PdfLayoutDiagnosticKind.Overflow);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-content-overflow" &&
                warning.Source == "Footer" &&
                warning.Severity == OfficeDiagnosticSeverity.Information &&
                warning.LayoutDiagnostic?.Kind == PdfLayoutDiagnosticKind.Overflow);
            Assert.DoesNotContain(report.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped");
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterTransformedShapeUsesVisibleBoundsForClippingDiagnostics() {
            OfficeShape shape = OfficeShape.Rectangle(24, 12);
            shape.FillColor = OfficeColor.Blue;
            shape.Transform = OfficeTransform.Scale(1.5D, 1D).Then(OfficeTransform.Translate(220D, 0D));
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Shape(shape, OfficeAlignment.Left))
                .Paragraph(paragraph => paragraph.AddText("Transformed header shape diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(bytes);
            PdfConversionWarning warning = Assert.Single(report.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Header");
            Assert.Equal(PdfLayoutDiagnosticKind.ClippedContent, warning.LayoutDiagnostic?.Kind);
            Assert.True((((warning.LayoutDiagnostic?.X)?.ToPoints()) ?? 0D) + (((warning.LayoutDiagnostic?.Width)?.ToPoints()) ?? 0D) > options.PageSetup.Size.Width.ToPoints());
            Assert.InRange(((warning.LayoutDiagnostic?.Width)?.ToPoints()) ?? 0D, 35.999D, 36.001D);
            Assert.True(report.HasLoss);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void HeaderFooterShapeClipBoundsConstrainBaseGeometryDiagnostics(bool transformed) {
            OfficeShape shape = OfficeShape.Rectangle(300, 12);
            shape.FillColor = OfficeColor.Blue;
            shape.ClipPath = OfficeClipPath.Rectangle(20, 12);
            if (transformed) {
                shape.Transform = OfficeTransform.Translate(5D, 0D);
            }

            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Shape(shape, OfficeAlignment.Left))
                .Paragraph(paragraph => paragraph.AddText("Header shape clip diagnostic body"))
                .ToBytes();

            Assert.NotEmpty(bytes);
            Assert.DoesNotContain(report.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped");
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterShapeShadowUsesVisibleBoundsForClippingDiagnostics() {
            OfficeShape shape = OfficeShape.Rectangle(24, 12);
            shape.FillColor = OfficeColor.Blue;
            shape.ClipPath = OfficeClipPath.Rectangle(12, 12);
            shape.Transform = OfficeTransform.Identity;
            shape.Shadow = new OfficeShadow(OfficeColor.Black, 0.5D, 45D, 0D);
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                CompressContentStreams = false,
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Shape(shape, OfficeAlignment.Right))
                .Paragraph(paragraph => paragraph.AddText("Header shape shadow diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(bytes);
            string rawPdf = PdfTestContentText.ReadDecoded(bytes);
            Assert.Equal(1, CountOccurrences(rawPdf, "0 0 12 12 re W n"));
            PdfConversionWarning warning = Assert.Single(report.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Header");
            Assert.Equal(PdfLayoutDiagnosticKind.ClippedContent, warning.LayoutDiagnostic?.Kind);
            Assert.InRange(((warning.LayoutDiagnostic?.X)?.ToPoints()) ?? 0D, 195.999D, 196.001D);
            Assert.InRange(((warning.LayoutDiagnostic?.Width)?.ToPoints()) ?? 0D, 68.999D, 69.001D);
            Assert.True(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterShapeStrokeUsesVisibleBoundsForClippingDiagnostics() {
            OfficeShape shape = OfficeShape.Rectangle(24, 12);
            shape.FillColor = OfficeColor.Blue;
            shape.StrokeColor = OfficeColor.Black;
            shape.StrokeWidth = 4;
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(1), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Shape(shape, OfficeAlignment.Left))
                .Paragraph(paragraph => paragraph.AddText("Header shape stroke diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(bytes);
            PdfConversionWarning warning = Assert.Single(report.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Header");
            Assert.Equal(PdfLayoutDiagnosticKind.ClippedContent, warning.LayoutDiagnostic?.Kind);
            Assert.InRange(((warning.LayoutDiagnostic?.X)?.ToPoints()) ?? 0D, -1.001D, -0.999D);
            Assert.InRange(((warning.LayoutDiagnostic?.Width)?.ToPoints()) ?? 0D, 27.999D, 28.001D);
            Assert.True(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterShapeMiterAndShadowUseVisibleBoundsForClippingDiagnostics() {
            OfficeShape shape = OfficeShape.Polygon(
                new OfficePoint(0, 0),
                new OfficePoint(100, 1),
                new OfficePoint(0, 2));
            shape.StrokeColor = OfficeColor.Black;
            shape.StrokeWidth = 4;
            shape.StrokeLineJoin = OfficeStrokeLineJoin.Miter;
            shape.StrokeMiterLimit = 200;
            shape.Shadow = new OfficeShadow(OfficeColor.Black, 0.5D, 30D, 0D);
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Shape(shape, OfficeAlignment.Right))
                .Paragraph(paragraph => paragraph.AddText("Header miter shadow diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(bytes);
            PdfConversionWarning warning = Assert.Single(report.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Header");
            Assert.Equal(PdfLayoutDiagnosticKind.ClippedContent, warning.LayoutDiagnostic?.Kind);
            Assert.True((((warning.LayoutDiagnostic?.X)?.ToPoints()) ?? 0D) + (((warning.LayoutDiagnostic?.Width)?.ToPoints()) ?? 0D) > options.PageSetup.Size.Width.ToPoints());
            Assert.True(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterUnpaintedAndEmptyClippedShapesDoNotReportVisibleBounds() {
            OfficeShape unpaintedLine = OfficeShape.Line(0, 0, 24, 12);
            unpaintedLine.Transform = OfficeTransform.Translate(300D, 0D);
            OfficeShape emptyClippedShape = OfficeShape.Rectangle(24, 12);
            emptyClippedShape.FillColor = OfficeColor.Blue;
            emptyClippedShape.ClipPath = OfficeClipPath.Empty();
            emptyClippedShape.Shadow = new OfficeShadow(OfficeColor.Black, 0.5D, 300D, 0D);
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header
                    .Shape(unpaintedLine, OfficeAlignment.Left)
                    .Shape(emptyClippedShape, OfficeAlignment.Right))
                .Paragraph(paragraph => paragraph.AddText("Header invisible shape diagnostic body"))
                .ToBytes();

            Assert.NotEmpty(bytes);
            Assert.DoesNotContain(report.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" ||
                warning.Code == "header-footer-content-overflow" ||
                warning.Code == "header-footer-zone-overlap");
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterImageBeyondPhysicalPageReportsClipping() {
            byte[] png = CreateMinimalRgbPng();
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(80), Right = global::OfficeIMO.OfficeLength.Points(80), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Image(png, global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(14), new PdfImageStyle { Alignment = OfficeAlignment.Center }))
                .Paragraph(paragraph => paragraph.AddText("Physical page clipping diagnostic body"))
                .ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.NotEmpty(bytes);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-page-bounds-clipped" &&
                warning.Source == "Header" &&
                warning.LayoutDiagnostic?.Kind == PdfLayoutDiagnosticKind.ClippedContent);
            Assert.True(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterContainedImageUsesVisibleBoundsForClippingDiagnostics() {
            byte[] portraitPng = PdfPngTestImages.CreateRgbPng(1, 4);
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(80), Right = global::OfficeIMO.OfficeLength.Points(80), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header.Image(portraitPng, global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(20), new PdfImageStyle { Alignment = OfficeAlignment.Center, Fit = OfficeImageFit.Contain }))
                .Paragraph(paragraph => paragraph.AddText("Contained header image body"))
                .ToBytes();

            Assert.NotEmpty(bytes);
            Assert.DoesNotContain(report.Warnings, warning => warning.Code == "header-footer-content-overflow");
            Assert.DoesNotContain(report.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped");
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterZonedContainedImageUsesVisibleBoundsForClippingDiagnostics() {
            byte[] portraitPng = PdfPngTestImages.CreateRgbPng(1, 4);
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(80), Right = global::OfficeIMO.OfficeLength.Points(80), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header
                    .Zones("H", null, null)
                    .Image(portraitPng, global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(20), new PdfImageStyle { Alignment = OfficeAlignment.Left, Fit = OfficeImageFit.Contain }))
                .Paragraph(paragraph => paragraph.AddText("Contained zoned header image body"))
                .ToBytes();

            Assert.NotEmpty(bytes);
            Assert.DoesNotContain(report.Warnings, warning => warning.Code == "header-footer-page-bounds-clipped");
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterVisualOnlyGroupsReportOverlap() {
            byte[] png = CreateMinimalRgbPng();
            var report = new PdfConversionReport();
            var options = new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(50), Bottom = global::OfficeIMO.OfficeLength.Points(50) }
                }
            }.ReportDiagnosticsTo(report, "OfficeIMO.Tests");

            byte[] bytes = PdfDocument.Create(options)
                .Header(header => header
                    .Image(png, global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(14), new PdfImageStyle { Alignment = OfficeAlignment.Left })
                    .Image(png, global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(14), new PdfImageStyle { Alignment = OfficeAlignment.Center }))
                .Paragraph(paragraph => paragraph.AddText("Visual-only header overlap body"))
                .ToBytes();

            Assert.NotEmpty(bytes);
            Assert.Contains(report.Warnings, warning =>
                warning.Code == "header-footer-zone-overlap" &&
                warning.Source == "Header" &&
                warning.Severity == OfficeDiagnosticSeverity.Information);
            Assert.False(report.HasLoss);
        }

        [Fact]
        public void HeaderFooterShapes_RenderInsideMarginAreasWithoutImplicitFooterText() {
            OfficeShape headerShape = OfficeShape.Rectangle(20, 10);
            headerShape.FillColor = OfficeColor.Red;
            headerShape.StrokeColor = OfficeColor.Black;
            headerShape.StrokeWidth = 1;

            OfficeShape footerShape = OfficeShape.Rectangle(22, 8);
            footerShape.FillColor = OfficeColor.Blue;
            footerShape.StrokeColor = OfficeColor.Green;
            footerShape.StrokeWidth = 1.5;

            var doc = PdfDocument.Create(new PdfCreateOptions {
                    PageSetup = {
                        Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(200)),
                        Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
                    },
                    DefaultFont = PdfStandardFont.Helvetica,
                    DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
                })
                .Header(header => header.Shape(headerShape, OfficeAlignment.Center).Text("HeaderShapeText"))
                .Footer(footer => footer.Shape(footerShape, OfficeAlignment.Right))
                .Paragraph(paragraph => paragraph.AddText("Header footer shape body"));

            byte[] bytes = doc.ToBytes();
            string rawPdf = PdfTestContentText.ReadDecoded(bytes);

            Assert.Contains("1 0 0 rg", rawPdf);
            Assert.Contains("0 0 1 rg", rawPdf);
            Assert.Contains("0 0.502 0 RG", rawPdf);
            Assert.Contains(" re B", rawPdf);
            using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
            var page = pdf.GetPage(1);
            string text = page.Text;
            Assert.Contains("HeaderShapeText", text);
            Assert.Contains("Header footer shape body", text);
            Assert.DoesNotContain("Page 1", text, StringComparison.Ordinal);

            var letters = page.Letters.ToList();
            string letterText = string.Concat(letters.Select(letter => letter.Value));
            int headerStart = letterText.IndexOf("HeaderShapeText", StringComparison.Ordinal);
            Assert.True(headerStart >= 0);
            var headerLetters = letters
                .Skip(headerStart)
                .Take("HeaderShapeText".Length)
                .ToList();
            double textLeft = headerLetters.Min(letter => letter.StartBaseLine.X);
            double textRight = headerLetters.Max(letter => letter.EndBaseLine.X);

            System.Text.RegularExpressions.Match headerPlacement = System.Text.RegularExpressions.Regex.Match(
                rawPdf,
                @"(?<x>-?\d+(?:\.\d+)?) (?<y>-?\d+(?:\.\d+)?) 20 10 re B",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant);
            Assert.True(headerPlacement.Success, "Expected the 20-by-10 header rectangle placement.");
            double headerShapeX = double.Parse(
                headerPlacement.Groups["x"].Value,
                System.Globalization.CultureInfo.InvariantCulture);

            Assert.True(headerShapeX >= textRight + 3.9D, "Aligned header text and shapes must not overlap.");
            Assert.InRange(Math.Abs((textLeft + headerShapeX + 20D) / 2D - 150D), 0D, 0.1D);

            System.Text.RegularExpressions.Match footerPlacement = System.Text.RegularExpressions.Regex.Match(
                rawPdf,
                @"(?<x>-?\d+(?:\.\d+)?) (?<y>-?\d+(?:\.\d+)?) 22 8 re B",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant);
            Assert.True(footerPlacement.Success, "Expected the 22-by-8 footer rectangle placement.");
            double footerShapeX = double.Parse(
                footerPlacement.Groups["x"].Value,
                System.Globalization.CultureInfo.InvariantCulture);
            Assert.InRange(footerShapeX, 247.99D, 248.01D);
        }

    }
}
