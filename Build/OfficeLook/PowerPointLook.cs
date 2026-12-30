using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using static OfficeIMO.OfficeLook.Samples;

namespace OfficeIMO.OfficeLook;

/// <summary>Writes the PowerPoint files. Every slide has its code and name at the top and the expected look below.</summary>
internal static class PowerPointLook {
    private const string Filler = "The harbour office keeps a short log of every boat that arrives before noon. Each entry names the crew, the cargo and the berth.";

    internal static void Write(LookBook book) {
        Charts(book);
        ChartOptions(book);
        Tables(book);
        Text(book);
        Shapes(book);
        Transitions(book);
        Animations(book);
        Design(book);
    }

    private static OfficeRect Box(double left, double top, double width, double height) => new(Cm(left), Cm(top), Cm(width), Cm(height));

    private sealed class Slides(LookBook book, PowerPointDocument deck, string file) {
        internal void Slide(string code, string title, string expected, Action<PowerPointSlide> body, bool darkSlide = false) {
            LookPage page = book.Add(file, code, title, expected);
            book.Try(page, () => {
                PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.TitleOnly);
                PowerPointTextBox head = slide.AddTitle($"{code}  {title}", Box(1, 0.5, 31, 1.4));
                head.FontSize = Pt(24);
                head.Color = Navy;
                PowerPointTextBox look = slide.AddTextBox("Should show: " + expected, Box(1, 1.9, 31, 1.8));
                look.FontSize = Pt(12);
                look.Italic = true;
                look.Color = Gray;
                if (darkSlide) head.FillColor = look.FillColor = White;
                body(slide);
            });
        }
    }

    private static void Deck(LookBook book, string file, Action<PowerPointDocument, Slides> body) {
        using PowerPointDocument deck = PowerPointDocument.Create(book.PathFor(file));
        body(deck, new Slides(book, deck, file));
        deck.Save();
        foreach (var error in deck.ValidateDocument()) book.Problem($"{file}: {error.Description}");
    }

    private static PowerPointChart Chart(PowerPointSlide slide, OfficeChartType type, OfficeChartData data, string? title) =>
        slide.AddChart(type, data, new PowerPointChartOptions { Title = title, Left = Cm(4), Top = Cm(4), Width = Cm(25), Height = Cm(14) });

    private static void Charts(LookBook book) => Deck(book, "powerpoint-charts.pptx", (deck, slides) => {
        int number = 0;
        foreach (ChartSample sample in Samples.Charts())
            slides.Slide($"PC{++number:00}", $"Chart: {sample.Name}", sample.Expected, slide => Chart(slide, sample.Type, sample.Data, sample.Name));
    });

    private static void ChartOptions(LookBook book) => Deck(book, "powerpoint-chart-options.pptx", (deck, slides) => {
        int number = 0;
        void Page(string title, string expected, Action<PowerPointSlide> body) => slides.Slide($"PO{++number:00}", title, expected, body);
        Page("Axis titles, scale and legend", "Column chart with the axis titles Quarter and Tons, a value axis from 0 to 100 in steps of 25, and the legend at the bottom.", slide =>
            Chart(slide, OfficeChartType.ColumnClustered, Quarters(), "Axis titles").CategoryAxisTitle("Quarter").ValueAxisTitle("Tons").ValueAxisScale(minimum: 0, maximum: 100, majorUnit: 25).Legend(OfficeChartLegendPosition.Bottom));
        Page("Label callouts", "Speech-bubble labels with the value for the North columns only, each pointing at its column.", slide =>
            Chart(slide, OfficeChartType.ColumnClustered, Quarters(), "Callouts").SetSeriesDataLabels(0).SetSeriesDataLabelCallouts(0, lineColor: Navy));
        Page("Pie labels", "Name and percentage on every slice, with white bold text inside the slices.", slide =>
            Chart(slide, OfficeChartType.Pie, OneSeries(), "Pie labels").DataLabels(showValue: false, showCategoryName: true, showPercent: true).DataLabelPosition(OfficeChartDataLabelPosition.InsideEnd).DataLabelTextStyle(fontSize: Pt(14), bold: true, color: White));
        Page("Second axis", "Blue columns for Tons on the left axis, and an orange line for Price on its own axis at the right (0 to about 6).", slide => Chart(slide, OfficeChartType.ColumnClustered, WordLook.Combined(), "Tons and price"));
        Page("Trend line and markers", "Three lines. North has large red circles and a red straight trend line.", slide =>
            Chart(slide, OfficeChartType.Line, Quarters(), "Trend").SetSeriesMarker(0, OfficeChartMarkerShape.Circle, Pt(12), Red, Red).SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear, color: Red)));
        Page("Area colors", "Pale blue chart background with a navy frame, and a white plot area with an orange frame.", slide =>
            Chart(slide, OfficeChartType.ColumnClustered, Quarters(), "Colors").ChartAreaStyle(fillColor: Pale, lineColor: Navy, lineWidth: Pt(2)).PlotAreaStyle(fillColor: White, lineColor: Orange, lineWidth: Pt(1.5)));
        slides.Slide($"PO{++number:00}", "Pie on a dark slide", "Navy slide background. The chart title, labels and legend are readable in white.", slide => {
            slide.BackgroundColor = Navy;
            Chart(slide, OfficeChartType.Pie, OneSeries(), "Dark slide").DataLabels(showValue: true).DataLabelTextStyle(color: White).TitleTextStyle(color: White).LegendTextStyle(color: White);
        }, darkSlide: true);
        Page("One labelled point", "Only the Q3 column of North has a label, and it is just its number. The other columns have none.", slide =>
            Chart(slide, OfficeChartType.ColumnClustered, Quarters(), "One label").SetSeriesDataLabelForPoint(0, 2, showValue: true));
        Page("One labelled slice with leader lines", "Only the second slice has a label, and it is just its number. The other slices have none.", slide =>
            Chart(slide, OfficeChartType.Pie, OneSeries(), "One label").SetSeriesDataLabelTemplateForPoint(0, 1, new OfficeChartDataLabelTemplate { ShowValue = true, ShowLeaderLines = true, Position = OfficeChartDataLabelPosition.OutsideEnd }));
    });

    private static void Fill(PowerPointTable table) {
        string[,] cells = { { "Berth", "Boat", "Cargo", "Tons" }, { "1", "Osprey", "Timber", "120" }, { "2", "Lantern", "Grain", "340" }, { "3", "Marlin", "Salt", "95" }, { "Total", "", "", "555" } };
        for (int row = 0; row < 5; row++) for (int column = 0; column < 4; column++) table.GetCell(row, column).Text = cells[row, column];
    }

    private static void Tables(LookBook book) => Deck(book, "powerpoint-tables.pptx", (deck, slides) => {
        int number = 0;
        foreach (PowerPointTableStyleInfo style in deck.TableStyles)
            slides.Slide($"PB{++number:00}", $"Table style {style.Name}", $"A table in PowerPoint's own style \"{style.Name}\". The header row stands out, and the text is readable on its background.", slide => {
                PowerPointTable table = slide.AddTable(5, 4, new PowerPointTableOptions { Style = style.StyleId, Left = Cm(4), Top = Cm(5), Width = Cm(25), Height = Cm(8), FirstRow = true, BandedRows = true });
                Fill(table);
            });
        slides.Slide($"PB{++number:00}", "Merged cells, borders and fills", "The top row is one cell. The cell \"Osprey\" is gold with a thick red frame, \"Salt\" has two diagonal lines, and the last row has text at the bottom right.", slide => {
            PowerPointTable table = slide.AddTable(5, 4, new PowerPointTableOptions { Left = Cm(4), Top = Cm(5), Width = Cm(25), Height = Cm(10) });
            Fill(table);
            table.MergeCells(0, 0, 0, 3);
            PowerPointTableCell osprey = table.GetCell(1, 1), salt = table.GetCell(3, 2);
            osprey.FillColor = Gold;
            osprey.Borders(PowerPointTableCellBorders.All, Red, Pt(4));
            salt.Borders(PowerPointTableCellBorders.Diagonals, Navy, Pt(1.5));
            table.ApplyToRow(4, cell => { cell.VerticalAlignment = OfficeTextVerticalAlignment.Bottom; cell.HorizontalAlignment = OfficeAlignment.Right; });
        });
    });

    private static void Text(LookBook book) => Deck(book, "powerpoint-text.pptx", (deck, slides) => {
        slides.Slide("PT01", "Character formatting", "Each line looks the way it reads.", slide => {
            PowerPointTextBox box = slide.AddTextBox("", Box(2, 4, 28, 13));
            box.Clear();
            void Line(string text, Action<PowerPointTextRun> run) => box.AddParagraph(text, run: value => { value.FontSize = Pt(18); run(value); });
            Line("Bold", run => run.Bold = true);
            Line("Italic", run => run.Italic = true);
            Line("Wavy underline", run => run.UnderlineStyle = OfficeTextDecorationStyle.Wavy);
            Line("Double strike", run => run.StrikethroughStyle = OfficeTextDecorationStyle.Double);
            Line("Small Capitals", run => run.Capitalization = OfficeCapitalization.SmallCaps);
            Line("Letters 5 pt apart", run => run.CharacterSpacing = Pt(5));
            Line("Yellow highlight", run => run.BackgroundColor = OfficeColor.Parse("FFFF00"));
            Line("Georgia green", run => { run.FontFamily = "Georgia"; run.Color = Green; });
            Line("Blue underlined link", run => run.Hyperlink = new Uri("https://example.com/harbour"));
            PowerPointParagraph water = box.AddParagraph("");
            water.AddText("Raised m").FontSize = Pt(18);
            water.AddText("2").Superscript();
            water.AddText(" and lowered H").FontSize = Pt(18);
            water.AddText("2").Subscript();
            water.AddText("O").FontSize = Pt(18);
        });
        slides.Slide("PT02", "Bullets and numbers", "Left: bullets on three levels, each further to the right and smaller or equal. Middle: 3., 4., 5. Right: a), b), c) and below I., II.", slide => {
            PowerPointTextBox left = slide.AddTextBox("", Box(1, 5, 10, 10)), middle = slide.AddTextBox("", Box(12, 5, 9, 10)), right = slide.AddTextBox("", Box(22, 5, 10, 10));
            left.SetBullets(new[] { "Arrivals" });
            left.AddList(new[] { "Morning" }, 1, '–');
            left.AddList(new[] { "Before eight" }, 2, '▪');
            middle.SetNumberedList(new[] { "Third", "Fourth", "Fifth" }, 3);
            right.SetNumberedList(new[] { "Rope", "Paint", "Oil" }, PowerPointNumberingScheme.AlphaLowerCharacterParenR);
            right.AddNumberedList(new[] { "One", "Two" }, PowerPointNumberingScheme.RomanUpperCharacterPeriod);
        });
        slides.Slide("PT03", "Text columns", "One frame with the text in three equal columns and a clear gap between them.", slide => {
            PowerPointTextBox box = slide.AddTextBox(string.Join(" ", Enumerable.Repeat(Filler, 6)), Box(2, 5, 29, 8));
            box.FontSize = Pt(14);
            box.TextColumnCount = 3;
            box.TextColumnSpacing = Cm(1);
            box.StrokeColor = Navy;
        });
        slides.Slide("PT04", "Text direction and position", "Five framed boxes: text at the top, in the middle, at the bottom, turned to read downwards, and turned to read upwards.", slide => {
            (string Text, OfficeTextVerticalAlignment? Vertical, OfficeDrawingTextDirection? Direction)[] boxes = { ("Top", OfficeTextVerticalAlignment.Top, null), ("Middle", OfficeTextVerticalAlignment.Center, null),
                ("Bottom", OfficeTextVerticalAlignment.Bottom, null), ("Downwards", null, OfficeDrawingTextDirection.Vertical), ("Upwards", null, OfficeDrawingTextDirection.Vertical270) };
            for (int index = 0; index < boxes.Length; index++) {
                PowerPointTextBox box = slide.AddTextBox(boxes[index].Text, Box(1 + index * 6.2, 6, 5.5, 8));
                box.TextAutoFit = PowerPointTextAutoFit.None;
                box.StrokeColor = Navy;
                if (boxes[index].Vertical != null) box.TextVerticalAlignment = boxes[index].Vertical;
                if (boxes[index].Direction != null) box.TextDirection = boxes[index].Direction;
            }
        });
        slides.Slide("PT05", "Text that shrinks, box that grows", "Left: long text that is small enough to stay inside its frame, at the latest after a click into the text. Right: a frame that is exactly as high as its text.", slide => {
            PowerPointTextBox shrink = slide.AddTextBox(Filler + " " + Filler, Box(2, 5, 12, 4)), grow = slide.AddTextBox(Filler, Box(18, 5, 12, 2));
            shrink.FontSize = grow.FontSize = Pt(20);
            shrink.TextAutoFit = PowerPointTextAutoFit.Normal;
            grow.TextAutoFit = PowerPointTextAutoFit.Shape;
            shrink.StrokeColor = grow.StrokeColor = Navy;
        });
        slides.Slide("PT06", "Spacing, indents and tabs", "First paragraph at double line spacing, second one with a first line indented by 2 cm, third one with three words at the left, centered at 10 cm, and ending at 20 cm.", slide => {
            PowerPointTextBox box = slide.AddTextBox("", Box(2, 4.5, 28, 12));
            box.SetParagraphs(new[] { Filler, Filler, "Left\tCenter\tRight" });
            box.FontSize = Pt(16);
            box.Paragraphs[0].LineSpacing = OfficeLineSpacing.Multiple(2);
            box.Paragraphs[1].FirstLineIndent = Cm(2);
            box.Paragraphs[2].TabStops(new[] { new PowerPointTabStop(Cm(10), OfficeTabAlignment.Center), new PowerPointTabStop(Cm(20), OfficeTabAlignment.Right) });
        });
    });

    private static void Shapes(LookBook book) => Deck(book, "powerpoint-shapes.pptx", (deck, slides) => {
        OfficePresetShapeType[] all = Enum.GetValues<OfficePresetShapeType>();
        int number = 0;
        foreach (OfficePresetShapeType[] part in all.Chunk(40)) {
            slides.Slide($"PS{++number:00}", $"Preset shapes, part {number}", "Shapes in pale blue with a navy outline, each with its name below. Every shape matches its name, and none is missing or just a rectangle by mistake.", slide => {
                for (int index = 0; index < part.Length; index++) {
                    double left = 1 + index % 10 * 3.2, top = 4 + index / 10 * 3.6;
                    PowerPointAutoShape shape = slide.AddShape(part[index], Cm(left), Cm(top), Cm(2.4), Cm(2));
                    shape.FillColor = Pale;
                    shape.StrokeColor = Navy;
                    PowerPointTextBox name = slide.AddTextBox(System.Text.RegularExpressions.Regex.Replace(part[index].ToString(), "(?<=[a-z0-9])(?=[A-Z])", " "), Box(left - 0.4, top + 2.05, 3.2, 1.2));
                    name.FontSize = Pt(7);
                }
            });
        }
        void Page(string title, string expected, Action<PowerPointSlide> body) => slides.Slide($"PS{++number:00}", title, expected, body);
        PowerPointAutoShape Tile(PowerPointSlide slide, int index, OfficeColor color) {
            PowerPointAutoShape tile = slide.AddShape(OfficePresetShapeType.RoundRectangle, Cm(2 + index * 6), Cm(7), Cm(4.5), Cm(4.5));
            tile.FillColor = color;
            return tile;
        }
        Page("Shape effects", "Five blue tiles: a soft gray shadow at the lower right, a gold glow all around, a mirror image below, soft blurred edges, and a blurred tile.", slide => {
            Tile(slide, 0, Blue).Shadow(OfficeColor.Parse("000000"), Pt(8), Pt(8), 45, 0.5);
            Tile(slide, 1, Blue).Glow(Gold, Pt(18), 0.8);
            Tile(slide, 2, Blue).Reflection();
            Tile(slide, 3, Blue).SoftEdges(Pt(14));
            Tile(slide, 4, Blue).Blur(Pt(12));
        });
        Page("Shape fills", "Five tiles: a blend from gold to red, a blend that spreads from the middle, a brick pattern, a picture, and blue that is half transparent over a black bar.", slide => {
            Tile(slide, 0, Blue).Fill = OfficeShapeFill.LinearGradient(0, Gold, Red);
            Tile(slide, 1, Blue).Fill = OfficeShapeFill.PathGradient(OfficeGradientPathShape.Circle, new[] { new OfficeGradientStop(0, White), new OfficeGradientStop(1, Blue) });
            Tile(slide, 2, Blue).Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.HorizontalBrick, Red, White);
            Tile(slide, 3, Blue).Fill = OfficeShapeFill.Picture(Picture(), "image/png");
            slide.AddRectangle(Cm(25.5), Cm(9), Cm(6), Cm(0.8)).FillColor = OfficeColor.Parse("000000");
            Tile(slide, 4, Blue).FillOpacity = 0.5;
        });
        Page("Lines and arrows", "Six level lines from top to bottom: solid, dashed, dotted, long dash and dot, then one with a triangle at the right end, and one with a round end at the left and a diamond at the right.", slide => {
            OfficeStrokeDashStyle[] dashes = { OfficeStrokeDashStyle.Solid, OfficeStrokeDashStyle.Dash, OfficeStrokeDashStyle.Dot, OfficeStrokeDashStyle.LongDashDot, OfficeStrokeDashStyle.Solid, OfficeStrokeDashStyle.Solid };
            for (int index = 0; index < 6; index++) {
                PowerPointAutoShape line = slide.AddLine(Cm(4), Cm(5 + index * 2), Cm(28), Cm(5 + index * 2));
                line.StrokeColor = Navy;
                line.StrokeWidth = Pt(4);
                line.StrokeDashStyle = dashes[index];
                if (index == 4) line.EndArrow = OfficeLineMarkerKind.Triangle;
                if (index == 5) { line.StartArrow = OfficeLineMarkerKind.Oval; line.EndArrow = OfficeLineMarkerKind.Diamond; }
            }
        });
        Page("Connectors, rotation and group", "Three boxes joined by an elbow arrow and a curved arrow that touch the boxes. Below: a box turned by 30 degrees, a triangle upside down, and a group of two boxes that moves as one.", slide => {
            PowerPointAutoShape At(double left, double top, OfficeColor color, OfficePresetShapeType type = OfficePresetShapeType.Rectangle) { PowerPointAutoShape shape = slide.AddShape(type, Cm(left), Cm(top), Cm(4), Cm(2)); shape.FillColor = color; return shape; }
            PowerPointAutoShape one = At(2, 5, Pale), two = At(13, 8, Pale), three = At(26, 5, Pale);
            slide.AddConnector(one, two, new PowerPointConnectorOptions { Kind = OfficeConnectorKind.Elbow, StrokeColor = Blue, StrokeWidth = Pt(2), EndArrow = OfficeLineMarkerKind.Triangle });
            slide.AddConnector(two, three, new PowerPointConnectorOptions { Kind = OfficeConnectorKind.Curved, StrokeColor = Orange, StrokeWidth = Pt(2), EndArrow = OfficeLineMarkerKind.Triangle });
            At(3, 14, Orange).Rotation = 30;
            At(12, 14, Green, OfficePresetShapeType.Triangle).VerticalFlip = true;
            slide.GroupShapes(new PowerPointShape[] { At(20, 14, Blue), At(25, 14, Gold) }, "Pair");
        });
        Page("Pictures", $"Five pictures. The first is {PictureLook}. Then: only its left half, shades of gray, brighter, and white parts replaced by nothing so the slide shows through the disc.", slide => {
            PowerPointImage Image(int index) => slide.AddImage(Picture(), Cm(1 + index * 6.4), Cm(7), Cm(5.8), Cm(3.6));
            Image(0);
            PowerPointImage half = Image(1);
            half.Crop = new OfficeImageSourceCrop(0, 0, 0.5, 0);
            half.Width = Cm(2.9);
            Image(2).Grayscale = true;
            Image(3).LuminanceBrightness = 40;
            Image(4).TransparentColor = White;
        });
        Page("Sound and embedded workbook", "Left: a round icon with three bars that plays a tone of one second in the slide show. Right: an icon or preview of an Excel workbook; a double-click opens it with 42 in A1.", slide => {
            using var sound = new MemoryStream(Tone());
            slide.AddAudio(sound, "audio/wav", ".wav", Cm(5), Cm(8), Cm(3), Cm(3));
            using var stream = new MemoryStream();
            using (var workbook = OfficeIMO.Excel.ExcelDocument.Create(stream)) {
                workbook.AddSheet("Numbers").SetValues(new (int, int, object)[] { (1, 1, 42) });
                workbook.Save(stream, new OfficeIMO.Excel.ExcelSaveOptions { Format = OfficeIMO.Excel.ExcelFileFormat.Xls });
            }
            stream.Position = 0;
            slide.AddEmbeddedObject(stream, "Excel.Sheet.8", Cm(16), Cm(7), Cm(8), Cm(5)).PreviewImage(Picture(), OfficeImageFormat.Png);
        });
    });

    private static void Transitions(LookBook book) => Deck(book, "powerpoint-transitions.pptx", (deck, slides) => {
        int number = 0;
        foreach (PowerPointSlideTransition transition in Enum.GetValues<PowerPointSlideTransition>()) {
            if (transition == PowerPointSlideTransition.None) continue;
            slides.Slide($"PR{++number:00}", $"Transition {transition}", $"In the slide show this slide comes in with \"{transition}\" in about one second. On the Transitions tab that effect is marked, not None.", slide => {
                slide.BackgroundColor = number % 2 == 0 ? Pale : White;
                slide.Transition = transition;
                slide.TransitionDurationSeconds = 1;
            });
        }
    });

    /// <summary>These two effects have no direction 0.</summary>
    private static byte Direction(PowerPointClassicAnimationEffect effect) =>
        effect is PowerPointClassicAnimationEffect.Strips or PowerPointClassicAnimationEffect.Wheel ? (byte)4 : (byte)0;

    private static void Animations(LookBook book) => Deck(book, "powerpoint-animations.pptx", (deck, slides) => {
        int number = 0;
        void Page(string title, string expected, Action<PowerPointSlide, PowerPointShape> body) => slides.Slide($"PA{++number:00}", title, expected, slide => {
            PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.RoundRectangle, Cm(12), Cm(7), Cm(9), Cm(5));
            shape.FillColor = Blue;
            body(slide, shape);
        });
        foreach (PowerPointClassicAnimationEffect effect in Enum.GetValues<PowerPointClassicAnimationEffect>())
            Page($"Entrance {effect}", $"In the slide show the blue tile is hidden at first and comes in with \"{effect}\" after a click.", (slide, shape) =>
                slide.AddClassicAnimation(shape, effect, new PowerPointClassicAnimationOptions { Direction = Direction(effect) }));
        foreach (PowerPointEmphasisEffect effect in Enum.GetValues<PowerPointEmphasisEffect>())
            Page($"Emphasis {effect}", $"The blue tile is visible from the start and does \"{effect}\" after a click, then stays visible.", (slide, shape) => slide.AddEmphasisAnimation(shape, effect));
        foreach (PowerPointExitEffect effect in Enum.GetValues<PowerPointExitEffect>())
            Page($"Exit {effect}", $"The blue tile is visible at first and goes away with \"{effect}\" after a click.", (slide, shape) => slide.AddExitAnimation(shape, effect));
        Page("Motion path", "After a click the blue tile moves to the right by a quarter of the slide.", (slide, shape) => slide.AddMotionAnimation(shape, "M 0 0 L 0.25 0 E"));
        Page("Rotation", "After a click the blue tile makes a half turn.", (slide, shape) => slide.AddRotationAnimation(shape, 180));
    });

    private static void Design(LookBook book) {
        Deck(book, "powerpoint-design.pptx", (deck, slides) => {
            slides.Slide("PD01", "Footer, date and number", "At the bottom: the date text 4 May 2026, \"Harbour log\" in the middle, and the slide number 1.", slide =>
                slide.HeaderFooter = new PowerPointHeaderFooter { ShowDate = true, DateText = "4 May 2026", ShowFooter = true, FooterText = "Harbour log", ShowSlideNumber = true });
            slides.Slide("PD02", "Background blend", "The slide background blends from white at the top left to pale blue at the bottom right.", slide => slide.BackgroundGradient(White, OfficeColor.Parse("9DC3E6"), 45));
            slides.Slide("PD03", "Background picture", $"The picture fills the whole slide behind the text ({PictureLook}).", slide => { using var stream = new MemoryStream(Picture()); slide.BackgroundImage(stream); }, darkSlide: true);
            slides.Slide("PD04", "Speaker notes and comment", "The notes below the slide read \"Speak slowly.\" The Comments pane has one comment by Robin Vale: \"Is this still right?\"", slide => {
                slide.Notes.Text = "Speak slowly.";
                slide.AddComment("Is this still right?", new PowerPointCommentAuthor("Robin Vale", "RV"));
            });
        });
        foreach ((string name, OfficeTheme theme) in new[] { ("boardroom", OfficeTheme.Boardroom), ("dark", OfficeTheme.Dark), ("modern", OfficeTheme.Modern) })
            Deck(book, $"powerpoint-theme-{name}.pptx", (deck, slides) => {
                deck.ApplyTheme(theme);
                string code = "PH" + char.ToUpperInvariant(name[0]);
                slides.Slide(code + "1", $"Theme {name}: table and chart", "The table, the chart and the text use colors that belong together, and all text is readable on the background.", slide => {
                    Fill(slide.AddTable(5, 4, new PowerPointTableOptions { Left = Cm(1), Top = Cm(5), Width = Cm(15), Height = Cm(8) }));
                    slide.AddChart(OfficeChartType.ColumnClustered, Quarters(), new PowerPointChartOptions { Title = "Quarters", Left = Cm(17), Top = Cm(5), Width = Cm(15), Height = Cm(10) });
                }, darkSlide: theme.IsDark);
                foreach (PowerPointSlideLayoutType layout in new[] { PowerPointSlideLayoutType.Title, PowerPointSlideLayoutType.Text }) {
                    LookPage page = book.Add($"powerpoint-theme-{name}.pptx", code + (layout == PowerPointSlideLayoutType.Title ? "2" : "3"), $"Theme {name}: {layout} layout",
                        "The title and the text stand in the places of the layout, in the font and colors of the theme. This slide has no caption of its own.");
                    book.Try(page, () => {
                        PowerPointSlide slide = deck.AddSlide(layout);
                        slide.AddTitle($"{page.Code} Harbour book");
                        if (layout == PowerPointSlideLayoutType.Title) slide.AddSubtitle("Log of the year");
                        else slide.AddList(new[] { "Arrivals", "Cargo", "Departures" });
                    });
                }
            });
    }
}
