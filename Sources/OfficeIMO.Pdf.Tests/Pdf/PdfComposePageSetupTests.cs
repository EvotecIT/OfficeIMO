using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    public partial class PdfDocumentScopePageOptionsTests {
        [Fact]
        public void ComposePage_RejectsInvalidPageSetupScalarsAtAssignment() {
            var pageWidthException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                PdfDocument.Create().Compose(c => c.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(792)))));
            Assert.Equal("width", pageWidthException.ParamName);




            var pageSizeException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                new OfficePageSize(OfficeIMO.OfficeLength.Points(612),OfficeIMO.OfficeLength.Points(0)));
            Assert.Equal("height", pageSizeException.ParamName);

            var defaultPageSizeException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                PdfDocument.Create().Compose(c => c.Page(page => page.Size(default))));
            Assert.Equal("size", defaultPageSizeException.ParamName);

            var uniformMarginException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                PdfDocument.Create().Compose(c => c.Page(page => page.Margin(global::OfficeIMO.OfficeLength.Points(-1)))));
            Assert.Equal("all", uniformMarginException.ParamName);




            var pageMarginsException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                PdfDocument.Create().Compose(c => c.Page(page => page.Margin(new OfficeInsets(OfficeIMO.OfficeLength.Points(10),OfficeIMO.OfficeLength.Points(-1),OfficeIMO.OfficeLength.Points(10),OfficeIMO.OfficeLength.Points(10))))));
            Assert.Equal("Margins.Top", pageMarginsException.ParamName);

            var documentPageNumberException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                PdfDocument.Create().PageNumberStart(0));
            Assert.Equal("PageNumberStart", documentPageNumberException.ParamName);

            var sectionPageNumberException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                PdfDocument.Create().Section(section => section.PageNumberStart(0)));
            Assert.Equal("PageNumberStart", sectionPageNumberException.ParamName);

            var pageNumberStyleException = Assert.Throws<ArgumentException>(() =>
                PdfDocument.Create().PageNumberStyle((PdfPageNumberStyle)99));
            Assert.Equal("PageNumberStyle", pageNumberStyleException.ParamName);
        }

        [Fact]
        public void ComposePage_AllowsMarginsBeforeLargerPageSizeAndKeepsImpossibleFrameRenderTime() {
            var doc = PdfDocument.Create();
            doc.Compose(c => c.Page(page => {
                page.Margin(global::OfficeIMO.OfficeLength.Points(400));
                page.Size(global::OfficeIMO.OfficeLength.Points(1000), global::OfficeIMO.OfficeLength.Points(1000));
                page.Content(content =>
                    content.Column(column =>
                        column.Item().Paragraph(p => p.AddText("Large page after margins."))));
            }));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            string text = Normalize(pdf.GetPage(1).Text);
            Assert.Contains("Largepageaftermargins", text, StringComparison.OrdinalIgnoreCase);

            var exception = Assert.Throws<ArgumentException>(() =>
                PdfDocument.Create().Compose(c => c.Page(page => {
                    page.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(200));
                    page.Margin(global::OfficeIMO.OfficeLength.Points(100));
                    page.Content(content =>
                        content.Column(column =>
                            column.Item().Paragraph(p => p.AddText("Impossible frame."))));
                })).ToBytes());

            Assert.Contains("PDF margins must leave a positive content width.", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void PdfOptionsPageSetupProperties_ApplyReusableValuesAndValidate() {
            var options = new PdfCreateOptions();
            options.PageSetup.Size = OfficePageSizes.A4.Landscape();
            options.PageSetup.Margins(new OfficeInsets(OfficeIMO.OfficeLength.Points(54), OfficeIMO.OfficeLength.Inches(1), OfficeIMO.OfficeLength.Points(54), OfficeIMO.OfficeLength.Inches(1)));

            Assert.InRange(options.PageSetup.Size.Width.ToPoints(), 841.0, 843.0);
            Assert.InRange(options.PageSetup.Size.Height.ToPoints(), 594.0, 596.0);
            Assert.Equal(OfficePageOrientation.Landscape, options.PageSetup.Orientation);
            AssertMargins(options.Margins, 54, 72, 54, 72);

            var exception = Assert.Throws<ArgumentOutOfRangeException>(() =>
                new PdfCreateOptions { PageSetup = { Size = default } });

            Assert.Equal("PageSize", exception.ParamName);

            var marginException = Assert.Throws<ArgumentOutOfRangeException>(() =>
                options.PageSetup.Margins(new OfficeInsets(OfficeIMO.OfficeLength.Points(-1), OfficeIMO.OfficeLength.Zero, OfficeIMO.OfficeLength.Zero, OfficeIMO.OfficeLength.Zero)));
            Assert.Equal("Margins.Left", marginException.ParamName);
            AssertMargins(options.Margins, 54, 72, 54, 72);
        }

        [Fact]
        public void PdfDocumentPageSetupFluent_AppliesToTopLevelFlowAndComposePages() {
            var doc = PdfDocument.Create()
                .Size(OfficePageSizes.A5)
                .Landscape()
                .Margin(OfficeInsets.Uniform(OfficeIMO.OfficeLength.Inches(0.5)))
                .Paragraph(p => p.AddText("Document default page setup."));

            doc.Compose(c => c.Page(page =>
                page.Content(content =>
                    content.Column(column =>
                        column.Item().Paragraph(p => p.AddText("Composed page inherits setup."))))));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            Assert.Equal(2, pdf.NumberOfPages);

            var page1 = pdf.GetPage(1);
            var page2 = pdf.GetPage(2);

            Assert.InRange(page1.Width, 594.0, 596.0);
            Assert.InRange(page1.Height, 419.0, 421.0);
            Assert.InRange(page2.Width, 594.0, 596.0);
            Assert.InRange(page2.Height, 419.0, 421.0);
            Assert.InRange(FindWordStartX(page1, "Document"), 35.5, 36.5);
            Assert.InRange(FindWordStartX(page2, "Composed"), 35.5, 36.5);
            Assert.Contains("Documentdefaultpagesetup", Normalize(page1.Text), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Composedpageinheritssetup", Normalize(page2.Text), StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void ComposePageMarginPreset_AppliesReusableMarginValue() {
            var doc = PdfDocument.Create();

            doc.Compose(c => c.Page(page => {
                page.Size(OfficePageSizes.A4);
                page.Margin(OfficeInsets.Uniform(OfficeIMO.OfficeLength.Inches(0.5)));
                page.Content(content =>
                    content.Column(column =>
                        column.Item().Paragraph(p => p.AddText("Narrow margin body."))));
            }));

            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            var firstBodyLetter = pdf.GetPage(1).Letters
                .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
                .OrderByDescending(letter => letter.StartBaseLine.Y)
                .ThenBy(letter => letter.StartBaseLine.X)
                .First();

            Assert.InRange(firstBodyLetter.StartBaseLine.X, 35.5, 36.5);
            Assert.Contains("Narrowmarginbody", Normalize(pdf.GetPage(1).Text), StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void ComposePagePageSetup_ChangesOnlyThatPageGroupSnapshot() {
            var options = new PdfCreateOptions();
            options.PageSetup.Footer.Text("Document footer");
            var doc = PdfDocument.Create(options);

            doc.Compose(c => {
                c.Page(page => {
                    page.PageSetup.Orientation = OfficePageOrientation.Landscape;
                    page.PageSetup.Footer.Text("Group footer");
                    page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("First group."))));
                });
                c.Page(page => page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Second group.")))));
            });

            Assert.Equal("Document footer", options.PageSetup.Footer.Format);
            Assert.Equal(OfficePageOrientation.Portrait, options.PageSetup.Orientation);
            using var pdf = PdfPigDocument.Open(new MemoryStream(doc.ToBytes()));
            var page1 = pdf.GetPage(1);
            var page2 = pdf.GetPage(2);
            Assert.True(page1.Width > page1.Height);
            Assert.Contains("Groupfooter", Normalize(page1.Text), StringComparison.OrdinalIgnoreCase);
            Assert.True(page2.Width < page2.Height);
            Assert.Contains("Documentfooter", Normalize(page2.Text), StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("Groupfooter", Normalize(page2.Text), StringComparison.OrdinalIgnoreCase);
        }

    }
}
