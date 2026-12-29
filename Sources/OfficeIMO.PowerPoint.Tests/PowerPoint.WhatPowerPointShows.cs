using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Markup that PowerPoint needs before it shows what was asked for.</summary>
    public class PowerPointWhatPowerPointShowsTests {
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";

        [Fact]
        public void AListThatContinuesRepeatsItsStartOnEveryItem() {
            using var deck = PowerPointDocument.Create();
            PowerPointTextBox box = deck.AddSlide().AddTextBox("");
            box.SetNumberedList(new[] { "Third", "Fourth" }, 3);
            box.AddParagraph("Fifth").Numbered(PowerPointNumberingScheme.ArabicPeriod);
            box.AddNumberedList(new[] { "One", "Two" }, PowerPointNumberingScheme.RomanUpperCharacterPeriod);

            Assert.Equal(new int?[] { 3, 3, 3, 1, null }, box.Paragraphs.Select(paragraph => paragraph.NumberingStartAt));
        }

        [Fact]
        public void AReflectionIsAMirrorImage() {
            using var deck = PowerPointDocument.Create();
            deck.AddSlide().AddRectangle(Points(10), Points(10), Points(100), Points(50)).Reflection();

            XElement reflection = Assert.Single(Slide(deck).Descendants(A + "reflection"));
            Assert.Equal((-100000, "b"), ((int)reflection.Attribute("sy")!, (string)reflection.Attribute("algn")!));
        }

        // PowerPoint draws the line of one of the two cells at an edge.
        [Fact]
        public void ABorderIsWrittenOnBothSidesOfAnEdge() {
            using var deck = PowerPointDocument.Create();
            PowerPointTable table = deck.AddSlide().AddTable(4, 4);
            table.MergeCells(1, 1, 2, 2);
            PowerPointTableCell cell = table.GetCell(1, 1);
            cell.Borders(PowerPointTableCellBorders.All, OfficeColor.Red, Points(4));

            Assert.Equal(new[] { "0,1 lnB", "0,2 lnB", "1,0 lnR", "1,1 lnB", "1,1 lnL", "1,1 lnR", "1,1 lnT", "1,3 lnL", "2,0 lnR", "2,3 lnL", "3,1 lnT", "3,2 lnT" }, Lines(deck));

            cell.ClearBorders(PowerPointTableCellBorders.All);

            Assert.Empty(Lines(deck));
        }

        [Fact]
        public void TheFooterLineIsSharedByDateFooterAndNumber() {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.HeaderFooter = new PowerPointHeaderFooter { ShowDate = true, DateText = "4 May 2026", ShowFooter = true, FooterText = "Harbour log", ShowSlideNumber = true };

            PowerPointTextBox[] parts = new[] { PowerPointPlaceholderType.DateAndTime, PowerPointPlaceholderType.Footer, PowerPointPlaceholderType.SlideNumber }
                .Select(type => slide.TextBoxes.Single(box => box.ShapePlaceholderType == type)).ToArray();
            Assert.Single(parts.Select(part => (part.Top, part.Height)).Distinct());
            Assert.All(parts, part => Assert.Equal(12D, part.Paragraphs[0].Runs.FirstOrDefault()?.FontSize?.ToPoints() ?? 12D));
            Assert.Equal(new[] { "l", "ctr", "r" }, Slide(deck).Descendants(P + "sp").Select(shape => (string?)shape.Descendants(A + "pPr").FirstOrDefault()?.Attribute("algn") ?? "l"));
            Assert.Empty(deck.ValidateWithSchema());
        }

        // PowerPoint's own table styles read the dark and light slots directly, so a dark deck may not swap them.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ADarkDeckKeepsItsDarkColorInTheDarkSlot(bool byColor) {
            using var deck = PowerPointDocument.Create(new PowerPointCreateOptions { Theme = byColor ? OfficeTheme.Default : OfficeTheme.Dark });
            OfficeThemePalette palette = OfficeTheme.Dark.Palette;
            if (byColor) deck.ThemeColor(OfficeColorRole.Background, palette.Background).ThemeColor(OfficeColorRole.Text, palette.Text);
            deck.AddSlide().AddTextBox("Night watch").Color = OfficeColor.Text;

            byte[] bytes = deck.ToBytes();
            XElement map = PackageEntries.ReadXml(bytes, "ppt/slideMasters/slideMaster1.xml").Root!.Element(P + "clrMap")!;
            Assert.Equal(("dk1", "lt1"), ((string)map.Attribute("bg1")!, (string)map.Attribute("tx1")!));
            Assert.Contains("tx1", Slide(deck).Descendants(A + "schemeClr").Select(color => (string)color.Attribute("val")!));
            using var reopened = PowerPointDocument.Load(new MemoryStream(bytes));
            Assert.Equal((palette.Background, palette.Text), (reopened.GetThemeColor(OfficeColorRole.Background)!.Value, reopened.GetThemeColor(OfficeColorRole.Text)!.Value));
            Assert.Equal((palette.Background, palette.Text), (reopened.GetTheme().Palette.Background, reopened.GetTheme().Palette.Text));
            Assert.Empty(deck.ValidateWithSchema());
        }

        // PowerPoint works out a fit only while someone edits the text.
        [Fact]
        public void SavingStoresHowTextFits() {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide();
            string text = string.Join(" ", Enumerable.Repeat("Every boat that arrives before noon is written down.", 8));
            PowerPointTextBox shrinks = slide.AddTextBox(text, Points(20), Points(20), Points(300), Points(100));
            PowerPointTextBox grows = slide.AddTextBox(text, Points(400), Points(20), Points(300), Points(100));
            PowerPointTextBox stated = slide.AddTextBox(text, Points(20), Points(300), Points(300), Points(100));
            shrinks.TextAutoFit = PowerPointTextAutoFit.Normal;
            grows.TextAutoFit = PowerPointTextAutoFit.Shape;
            stated.TextAutoFitOptions = new PowerPointTextAutoFitOptions(90);
            foreach (PowerPointTextBox box in new[] { shrinks, grows, stated }) box.FontSize = Points(20);

            deck.ToBytes();

            Assert.InRange(shrinks.TextAutoFitOptions!.Value.FontScalePercent!.Value, 25D, 80D);
            Assert.InRange(grows.Height.ToPoints(), 200D, 500D);
            Assert.Equal((20D, 90D), (grows.Top.ToPoints(), stated.TextAutoFitOptions!.Value.FontScalePercent!.Value));

            shrinks.Text = grows.Text = "Short";
            deck.ToBytes();

            Assert.Null(shrinks.TextAutoFitOptions!.Value.FontScalePercent);
            Assert.InRange(grows.Height.ToPoints(), 20D, 50D);
            Assert.Empty(deck.ValidateWithSchema());
        }

        private static string[] Lines(PowerPointDocument deck) => Slide(deck).Descendants(A + "tr").SelectMany((row, r) => row.Elements(A + "tc").SelectMany((cell, c) =>
            cell.Element(A + "tcPr")?.Elements().Where(line => line.Name.LocalName.StartsWith("ln", StringComparison.Ordinal)).Select(line => $"{r},{c} {line.Name.LocalName}")
            ?? Array.Empty<string>())).OrderBy(line => line, StringComparer.Ordinal).ToArray();

        private static XElement Slide(PowerPointDocument deck) => PackageEntries.ReadXml(deck.ToBytes(), "ppt/slides/slide1.xml").Root!;

        private static OfficeLength Points(double value) => OfficeLength.Points(value);
    }
}
