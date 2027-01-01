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

            // A list on a lower level has a count of its own.
            PowerPointTextBox nested = deck.Slides[0].AddTextBox("");
            nested.SetNumberedList(new[] { "Third" }, 3);
            nested.AddNumberedList(new[] { "One", "Two" }, start: 1, level: 1);
            PowerPointParagraph lowered = nested.AddParagraph("Three");
            lowered.Level = 0;
            lowered.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            lowered.Level = 1;
            PowerPointParagraph raised = nested.AddParagraph("Fourth");
            raised.Numbered(PowerPointNumberingScheme.ArabicPeriod);
            raised.Level = 0;
            Assert.Equal(new int?[] { 3, 1, null, null, 3 }, nested.Paragraphs.Select(paragraph => paragraph.NumberingStartAt));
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

            string[] outline = {
                "0,1 lnB", "0,2 lnB", "1,0 lnR", "1,1 lnB", "1,1 lnL", "1,1 lnR", "1,1 lnT", "1,2 lnR", "1,2 lnT", "1,3 lnL",
                "2,0 lnR", "2,1 lnB", "2,1 lnL", "2,2 lnB", "2,2 lnR", "2,3 lnL", "3,1 lnT", "3,2 lnT"
            };
            Assert.Equal(outline, Lines(deck));

            // The left side of a covered cell is inside the merged cell, so its neighbour's line is not on it.
            table.GetCell(1, 2).ClearBorders(PowerPointTableCellBorders.Left);
            Assert.Equal(outline, Lines(deck));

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

        // PowerPoint draws a typed title without defaults in its paragraph in black, also on a dark slide.
        [Fact]
        public void TypedChartTitlesHaveTheThemeColor() {
            using var deck = PowerPointDocument.Create(new PowerPointCreateOptions { Theme = OfficeTheme.Dark });
            PowerPointChart chart = deck.AddSlide().AddChart(OfficeChartType.ColumnClustered,
                new OfficeChartData(new[] { "Q1" }, new[] { new OfficeSeries("North", new[] { 4D }) }));
            chart.Title = "Tons";
            chart.Title = "Tons by quarter";
            chart.ValueAxisTitle("Tons");

            byte[] saved = deck.ToBytes();
            XDocument part = PackageEntries.ReadXml(saved, PackageEntries.Names(saved).Single(name => name.StartsWith("ppt/charts/chart", StringComparison.Ordinal)));
            XElement[] titles = part.Descendants().Where(element => element.Name.LocalName == "title").ToArray();
            Assert.Equal(2, titles.Length);
            Assert.All(titles, title => Assert.NotNull(title.Descendants(A + "p").Single().Element(A + "pPr")?.Element(A + "defRPr")));
            Assert.Equal("tx1", (string?)titles[0].Descendants(A + "schemeClr").Single().Attribute("val"));
            Assert.Empty(deck.ValidateWithSchema());
        }

        // The widths are those of the real Aptos, whichever font this machine measures with. PowerPoint draws whole point sizes.
        [Fact]
        public void TheStoredFitLeavesRoomForTheRealFont() {
            const string text = "The harbour office keeps a short log of every boat that arrives before noon. Each entry names the crew, the cargo and the berth.";
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide();
            PowerPointTextBox shrinks = slide.AddTextBox(text + " " + text, Points(260), Points(80), Points(300), Points(100));
            PowerPointTextBox grows = slide.AddTextBox(text, Points(600), Points(80), Points(300), Points(40));
            foreach (PowerPointTextBox box in new[] { shrinks, grows }) box.FontSize = Points(20);
            shrinks.TextAutoFit = PowerPointTextAutoFit.Normal;
            grows.TextAutoFit = PowerPointTextAutoFit.Shape;

            deck.ToBytes();

            // Six lines at 14 points with a fifth less line spacing and five lines at 20 points, at 1.2 times the size, in insets of 3.6 points.
            Assert.InRange(shrinks.TextAutoFitOptions!.Value.FontScalePercent!.Value, 50D, 70D);
            Assert.InRange(grows.Height.ToPoints(), 127D, 152D);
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
            var copy = (PowerPointTextBox)slide.DuplicateShape(shrinks);
            var turned = (PowerPointTextBox)slide.DuplicateShape(grows);
            turned.Rotation = 90D;
            (double Left, double Top) middle = (turned.Left.ToPoints() + 150D, turned.Top.ToPoints() + 50D);

            deck.ToBytes();

            Assert.Equal(shrinks.TextAutoFitOptions!.Value.FontScalePercent, copy.TextAutoFitOptions!.Value.FontScalePercent);
            // The top of a box that lies on its right side is its right edge, which stays where it was.
            Assert.Equal(middle.Left + 50D, turned.Left.ToPoints() + 150D + turned.Height.ToPoints() / 2D, 1);
            Assert.Equal(middle.Top, turned.Top.ToPoints() + turned.Height.ToPoints() / 2D, 1);

            Assert.InRange(shrinks.TextAutoFitOptions!.Value.FontScalePercent!.Value, 25D, 80D);
            Assert.InRange(grows.Height.ToPoints(), 200D, 500D);
            Assert.Equal((20D, 90D), (grows.Top.ToPoints(), stated.TextAutoFitOptions!.Value.FontScalePercent!.Value));

            shrinks.Text = grows.Text = "Short";
            deck.ToBytes();

            Assert.Null(shrinks.TextAutoFitOptions!.Value.FontScalePercent);
            Assert.InRange(grows.Height.ToPoints(), 20D, 50D);

            // Boxes that went with their slide no longer count.
            deck.DuplicateSlide(0);
            deck.RemoveSlide(1);
            deck.ToBytes();
            Assert.Empty(deck.ValidateWithSchema());
        }

        // The fit is measured for lines, which says nothing about letters stacked on each other.
        [Fact]
        public void SavingLeavesTheFitOfStackedLettersAlone() {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide();
            string text = string.Join(" ", Enumerable.Repeat("Every boat that arrives before noon is written down.", 8));
            PowerPointTextBox stored = slide.AddTextBox(text, Points(20), Points(20), Points(300), Points(100));
            stored.FontSize = Points(20);
            stored.TextAutoFit = PowerPointTextAutoFit.Normal;
            PowerPointTextBox stacked = (PowerPointTextBox)slide.DuplicateShape(stored);
            stacked.TextDirection = OfficeDrawingTextDirection.WordArtVertical;
            deck.ToBytes();
            double? scale = stored.TextAutoFitOptions!.Value.FontScalePercent;
            Assert.NotNull(scale);
            Assert.Null(stacked.TextAutoFitOptions!.Value.FontScalePercent);

            stored.TextDirection = OfficeDrawingTextDirection.WordArtVertical;
            stored.Text = "Short";
            deck.ToBytes();

            Assert.Equal(scale, stored.TextAutoFitOptions!.Value.FontScalePercent);
        }

        // Versions 4.0 and 4.1 kept the light color of a dark deck in the dark slot, and named the slots in the slides.
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ADarkDeckOfVersion41KeepsItsColors(bool toDark) {
            OfficeThemePalette palette = OfficeTheme.Dark.Palette;
            byte[] bytes;
            using (var made = PowerPointDocument.Create(new PowerPointCreateOptions { Theme = OfficeTheme.Dark })) {
                made.AddSlide().AddTextBox("Night watch").Color = OfficeColor.Text;
                bytes = made.ToBytes();
            }
            bytes = PackageEntries.Rewrite(bytes, "ppt/slides/slide1.xml", xml => xml.Replace("\"tx1\"", "\"dk1\""));
            bytes = PackageEntries.Rewrite(bytes, "ppt/slideMasters/slideMaster1.xml", xml => xml.Replace("bg1=\"dk1\" tx1=\"lt1\" bg2=\"dk2\" tx2=\"lt2\"", "bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\""));
            bytes = PackageEntries.Rewrite(bytes, "ppt/theme/theme1.xml", xml => xml.Replace("lt1>", "xx1>"));
            bytes = PackageEntries.Rewrite(bytes, "ppt/theme/theme1.xml", xml => xml.Replace("dk1>", "lt1>"));
            bytes = PackageEntries.Rewrite(bytes, "ppt/theme/theme1.xml", xml => xml.Replace("xx1>", "dk1>"));
            using var deck = PowerPointDocument.Load(new MemoryStream(bytes));

            Assert.Equal((palette.Background, palette.Text), (deck.GetThemeColor(OfficeColorRole.Background)!.Value, deck.GetThemeColor(OfficeColorRole.Text)!.Value));
            byte[] saved = deck.ToBytes();
            Assert.Equal(PackageEntries.ReadXml(bytes, "ppt/theme/theme1.xml").ToString(), PackageEntries.ReadXml(saved, "ppt/theme/theme1.xml").ToString());
            Assert.Equal("lt1", (string?)Map(saved).Attribute("bg1"));

            OfficeTheme theme = toDark ? OfficeTheme.Dark : OfficeTheme.Modern;
            deck.ApplyTheme(theme);

            saved = deck.ToBytes();
            Assert.Equal(toDark ? ("dk1", "lt1") : ("lt1", "dk1"), ((string)Map(saved).Attribute("bg1")!, (string)Map(saved).Attribute("tx1")!));
            using var reopened = PowerPointDocument.Load(new MemoryStream(saved));
            Assert.Equal((theme.Palette.Background, theme.Palette.Text), (reopened.GetTheme().Palette.Background, reopened.GetTheme().Palette.Text));
            Assert.Equal(theme.Palette.Text, reopened.Slides[0].TextBoxes.Single(box => box.Text == "Night watch").Color!.Value.Resolve(reopened.GetTheme()));
            if (toDark) Assert.DoesNotContain("dk1", Slide(deck).Descendants(A + "schemeClr").Select(color => (string?)color.Attribute("val")));

            static XElement Map(byte[] package) => PackageEntries.ReadXml(package, "ppt/slideMasters/slideMaster1.xml").Root!.Element(P + "clrMap")!;
        }

        [Theory]
        [InlineData(OfficeDiagramKind.Process)]
        [InlineData(OfficeDiagramKind.HorizontalList)]
        public void ACopiedDiagramIsEditedOnItsOwn(OfficeDiagramKind kind) {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide();
            PowerPointSmartArt original = slide.AddSmartArt(kind, new[] { "Arrive", "Leave" });
            var copy = (PowerPointSmartArt)original.Duplicate();

            original.NodeTexts[0] = "Unload";

            using var reopened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
            Assert.Equal(new[] { "Unload", "Arrive" }, reopened.Slides[0].SmartArts.Select(diagram => diagram.NodeTexts[0]));
            original.Remove();
            Assert.Equal("Arrive", copy.NodeTexts[0]);
            Assert.Empty(deck.ValidateWithSchema());

            // The parts of a diagram go with it, its stored drawing too.
            string[] kept = PackageEntries.Names(deck.ToBytes()).Where(name => name.Contains("diagrams/")).ToArray();
            Assert.Equal(kept.Length, kept.Select(name => new string(name.Where(letter => !char.IsDigit(letter)).ToArray())).Distinct().Count());
            copy.Remove();
            Assert.DoesNotContain(PackageEntries.Names(deck.ToBytes()), name => name.Contains("diagrams/"));
        }

        private static string[] Lines(PowerPointDocument deck) => Slide(deck).Descendants(A + "tr").SelectMany((row, r) => row.Elements(A + "tc").SelectMany((cell, c) =>
            cell.Element(A + "tcPr")?.Elements().Where(line => line.Name.LocalName.StartsWith("ln", StringComparison.Ordinal)).Select(line => $"{r},{c} {line.Name.LocalName}")
            ?? Array.Empty<string>())).OrderBy(line => line, StringComparer.Ordinal).ToArray();

        private static XElement Slide(PowerPointDocument deck) => PackageEntries.ReadXml(deck.ToBytes(), "ppt/slides/slide1.xml").Root!;

        private static OfficeLength Points(double value) => OfficeLength.Points(value);
    }
}
