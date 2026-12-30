using OfficeIMO.Drawing;
using OfficeIMO.Word;
using static OfficeIMO.OfficeLook.Samples;

namespace OfficeIMO.OfficeLook;

/// <summary>Writes the Word files. Every page starts with its code, its name and the expected look.</summary>
internal static class WordLook {
    private const string Filler = "The harbour office keeps a short log of every boat that arrives before noon. "
        + "Each entry names the crew, the cargo and the berth, and the clerk signs it before the tide turns. ";

    internal static void Write(LookBook book) {
        Text(book);
        Lists(book);
        Tables(book);
        Charts(book);
        Drawings(book);
        Layout(book);
        PageNumbers(book);
        Watermarks(book);
        SectionWatermarks(book);
        Controls(book);
        Equations(book);
        References(book);
        Backgrounds(book);
        Covers(book);
    }

    /// <summary>Starts a new page in a document that has one section, and writes the caption.</summary>
    private sealed class Pages(LookBook book, WordDocument document, string file) {
        private bool _started;

        internal void Page(string code, string title, string expected, Action body, Action? before = null) {
            LookPage page = book.Add(file, code, title, expected);
            book.Try(page, () => {
                if (before != null) before();
                else if (_started) document.AddPageBreak();
                _started = true;
                Caption(document, page);
                body();
            });
        }

        internal WordSection NextSection() => _started ? document.AddSection(WordSectionBreakType.NextPage) : document.Sections[0];
    }

    private static void Caption(WordDocument document, LookPage page) {
        WordParagraph title = document.AddParagraph($"{page.Code}  {page.Title}");
        title.Bold = true;
        title.FontSize = Pt(16);
        title.Color = Navy;
        WordParagraph look = document.AddParagraph("Should show: " + page.Expected);
        look.Italic = true;
        look.FontSize = Pt(10);
        look.Color = Gray;
        look.SpacingAfter = Pt(12);
    }

    private static void Document(LookBook book, string file, Action<WordDocument, Pages> body) {
        using WordDocument document = WordDocument.Create(book.PathFor(file));
        body(document, new Pages(book, document, file));
        document.Save();
    }

    private static void Text(LookBook book) => Document(book, "word-text.docx", (document, pages) => {
        pages.Page("WT01", "Character formatting", "Each line looks the way it reads: bold, italic, underlined, struck through, small capitals, capitals, raised, lowered, wide, highlighted, and so on.", () => {
            document.AddParagraph("Bold text").Bold = true;
            document.AddParagraph("Italic text").Italic = true;
            document.AddParagraph("Struck through").Strikethrough = true;
            document.AddParagraph("Double strike").StrikethroughStyle = OfficeTextDecorationStyle.Double;
            document.AddParagraph("Small Capitals").Capitalization = OfficeCapitalization.SmallCaps;
            document.AddParagraph("all capitals").Capitalization = OfficeCapitalization.AllCaps;
            document.AddParagraph("Raised: E = mc").AddText("2").Superscript();
            document.AddParagraph("Lowered: H").AddText("2").Subscript();
            document.AddParagraph("Letters 3 pt apart").CharacterSpacing = Pt(3);
            document.AddParagraph("Letters at 150% width").CharacterScale = 150;
            document.AddParagraph("Yellow highlight").Highlight = WordHighlightColor.Yellow;
            document.AddParagraph("White text on dark red").Color(White).BackgroundColor(Red);
            document.AddParagraph("Outline letters").Outline().FontSize(Pt(20));
            document.AddParagraph("Shadow letters").Shadow().FontSize(Pt(20));
            document.AddParagraph("Embossed letters").Emboss().FontSize(Pt(20));
            document.AddParagraph("Georgia 18 pt, green").FontFamily("Georgia").FontSize(Pt(18)).Color(Green);
        });
        pages.Page("WT02", "Underline styles", "Every line has the underline that its text names. The last line underlines words only, not the spaces.", () => {
            foreach (OfficeTextDecorationStyle style in new[] {
                OfficeTextDecorationStyle.Single, OfficeTextDecorationStyle.Double, OfficeTextDecorationStyle.Thick, OfficeTextDecorationStyle.Dotted,
                OfficeTextDecorationStyle.DottedHeavy, OfficeTextDecorationStyle.Dashed, OfficeTextDecorationStyle.DashedLong, OfficeTextDecorationStyle.DotDash,
                OfficeTextDecorationStyle.DotDotDash, OfficeTextDecorationStyle.Wavy, OfficeTextDecorationStyle.WavyDouble, OfficeTextDecorationStyle.Words })
                document.AddParagraph($"Underline style {style} on this line").UnderlineStyle = style;
        });
        pages.Page("WT03", "Alignment and indents", "Seven paragraphs: left, centered, right, justified with straight edges on both sides, indented 2 cm on both sides, first line indented, and first line hanging out to the left.", () => {
            string text = Filler + Filler;
            document.AddParagraph("Left. " + Filler).Alignment = OfficeAlignment.Left;
            document.AddParagraph("Center. " + Filler).Alignment = OfficeAlignment.Center;
            document.AddParagraph("Right. " + Filler).Alignment = OfficeAlignment.Right;
            document.AddParagraph("Justify. " + text).Alignment = OfficeAlignment.Justify;
            document.AddParagraph("Both sides 2 cm. " + text).IndentStart(Cm(2)).IndentEnd(Cm(2));
            document.AddParagraph("First line 1.5 cm. " + text).FirstLineIndent = Cm(1.5);
            document.AddParagraph("Hanging 1.5 cm. " + text).IndentStart(Cm(1.5)).HangingIndent(Cm(1.5));
        });
        pages.Page("WT04", "Paragraph borders and shading", "A paragraph in a blue box with a light blue background, a paragraph with only a thick red line at the left, and a paragraph with a gray striped background.", () => {
            WordParagraph box = document.AddParagraph("Boxed. " + Filler);
            box.ParagraphFillColor = Pale;
            box.Borders.TopStyle = box.Borders.BottomStyle = box.Borders.LeftStyle = box.Borders.RightStyle = WordBorderStyle.Single;
            box.Borders.TopColor = box.Borders.BottomColor = box.Borders.LeftColor = box.Borders.RightColor = Blue;
            box.Borders.TopSize = box.Borders.BottomSize = box.Borders.LeftSize = box.Borders.RightSize = Pt(1.5);
            box.SpacingAfter = Pt(18);
            WordParagraph bar = document.AddParagraph("Bar at the left. " + Filler);
            bar.Borders.LeftStyle = WordBorderStyle.Single;
            bar.Borders.LeftColor = Red;
            bar.Borders.LeftSize = Pt(6);
            bar.SpacingAfter = Pt(18);
            document.AddParagraph("Stripes. " + Filler).ShadingPattern = WordShadingPattern.ThinHorizontalStripe;
        });
        pages.Page("WT05", "Line and paragraph spacing", "Three blocks: single spacing, double spacing, and lines exactly 12 pt high. Between the blocks is a gap of 30 pt.", () => {
            document.AddParagraph("Single. " + Filler + Filler).LineSpacing(OfficeLineSpacing.Multiple(1)).SpacingAfter(Pt(30));
            document.AddParagraph("Double. " + Filler + Filler).LineSpacing(OfficeLineSpacing.Multiple(2)).SpacingAfter(Pt(30));
            document.AddParagraph("Exactly 12 pt. " + Filler + Filler).LineSpacing(OfficeLineSpacing.Exact(Pt(12)));
        });
        pages.Page("WT06", "Tab stops", "Three price lines with a dotted leader from the name to a price that ends at the same right edge, then one line with words at the left, centered at 8 cm and ending at 15 cm, then three numbers lined up on the decimal point.", () => {
            foreach ((string name, string price) in new[] { ("Tea", "2.40"), ("Harbour breakfast", "11.90"), ("Soup", "105.00") }) {
                WordParagraph line = document.AddParagraph(name);
                line.AddTabStop(Cm(12), WordTabAlignment.Right, WordTabLeader.Dot);
                line.AddTab().AddText(price);
            }
            WordParagraph three = document.AddParagraph("Left");
            three.AddTabStop(Cm(8), WordTabAlignment.Center);
            three.AddTabStop(Cm(15), WordTabAlignment.Right);
            three.AddTab().AddText("Center").AddTab().AddText("Right");
            foreach (string number in new[] { "1.5", "22.75", "333.125" }) {
                WordParagraph line = document.AddParagraph("");
                line.AddTabStop(Cm(6), WordTabAlignment.Decimal);
                line.AddTab().AddText(number);
            }
        });
        pages.Page("WT07", "Built-in styles", "Title, Subtitle and Heading 1 to 6, each different in size or color and clearly different from the last line, which is body text.", () => {
            document.AddParagraph("Title").Style = WordParagraphStyle.Title;
            document.AddParagraph("Subtitle").Style = WordParagraphStyle.Subtitle;
            for (int level = 1; level <= 6; level++) document.AddParagraph($"Heading {level}").Style = Enum.Parse<WordParagraphStyle>("Heading" + level);
            document.AddParagraph("Body text. " + Filler);
        });
        pages.Page("WT08", "Horizontal lines, callout, code and links", "A thin black line, a double blue line, a colored note box with a title, a block of code in a fixed-width font, and a blue underlined link.", () => {
            document.AddHorizontalLine();
            document.AddHorizontalLine(WordBorderStyle.Double, Blue, 24);
            document.AddCallout(OfficeCalloutKind.Info, "Please note", "The gate closes at six.");
            document.AddCodeBlock("if (tide > 4) {\n    CloseGate();\n}", "csharp");
            document.AddHyperlink("Harbour rules", new Uri("https://example.com/harbour"), new WordHyperlinkOptions { ApplyStyle = true });
        });
        pages.Page("WT09", "Right-to-left paragraph", "An Arabic sentence that starts at the right edge of the page and reads from right to left, with the full stop at its left end.", () => {
            WordParagraph line = document.AddParagraph("مرحبا بكم في مكتب الميناء.");
            line.RightToLeft = true;
            line.FontSizeComplexScript = Pt(18);
            line.FontSize = Pt(18);
        });
        pages.Page("WT10", "Tracked changes and comments", "In the first sentence \"best effort\" is struck through and \"48 hours\" is underlined, both in a reviewer color. The second sentence has a comment by Robin Vale in the margin with one reply.", () => {
            WordParagraph tracked = document.AddParagraph("We answer within ");
            tracked.AddDeletedText("best effort", "Robin Vale", new DateTimeOffset(2026, 5, 4, 9, 0, 0, TimeSpan.Zero));
            tracked.AddInsertedText("48 hours", "Robin Vale", new DateTimeOffset(2026, 5, 4, 9, 1, 0, TimeSpan.Zero));
            document.AddParagraph("The fee is due in May.").AddComment("Is this still right?", "Robin Vale", "RV");
            document.Comments.Last().AddReply("Yes, checked today.", "Sam Reed", "SR");
        });
    });

    private static void Lists(LookBook book) => Document(book, "word-lists.docx", (document, pages) => {
        int number = 0;
        foreach (WordListStyle style in Enum.GetValues<WordListStyle>()) {
            if (style is WordListStyle.Custom) continue;
            number++;
            pages.Page($"WL{number:00}", $"List style {style}", ListLook(style), () => {
                WordList list = document.AddList(style);
                list.AddItem("First item");
                list.AddItem("Second item");
                list.AddItem("Below the second", 1);
                list.AddItem("Also below the second", 1);
                list.AddItem("Two levels below", 2);
                list.AddItem("Third item");
            });
        }
        pages.Page($"WL{++number:00}", "List that starts at 5, and a second list", "The first list reads 5, 6, 7. The second list starts again at 1.", () => {
            WordList first = document.AddList(WordListStyle.Numbered);
            first.StartNumberingValue(5);
            foreach (string text in new[] { "Fifth", "Sixth", "Seventh" }) first.AddItem(text);
            document.AddParagraph("Text between the lists.");
            WordList second = document.AddList(WordListStyle.Numbered);
            foreach (string text in new[] { "First", "Second" }) second.AddItem(text);
        });
        pages.Page($"WL{++number:00}", "Bullet symbols", "Eight short lists. Each bullet is the symbol its text names, not an empty box and not a letter.", () => {
            foreach (WordListLevelKind kind in new[] { WordListLevelKind.BulletSquare, WordListLevelKind.BulletDiamond, WordListLevelKind.BulletArrow,
                WordListLevelKind.BulletCheckmark, WordListLevelKind.BulletClubs, WordListLevelKind.BulletOpenCircle, WordListLevelKind.BulletSolidRound, WordListLevelKind.BulletBlackCircle }) {
                WordList list = document.AddCustomList();
                list.Numbering.AddLevel(new WordListLevel(kind));
                list.AddItem($"{kind}");
            }
        });
        pages.Page($"WL{++number:00}", "Colored and picture bullets", "Two items with a large red star as the bullet, then two items with a small four-colored picture as the bullet.", () => {
            WordList stars = document.AddCustomBulletList('★', "Segoe UI Symbol", Red, Pt(16));
            stars.AddItem("Red star");
            stars.AddItem("Red star");
            using var stream = new MemoryStream(Picture(32, 32));
            WordList pictures = document.AddPictureBulletList(stream);
            pictures.AddItem("Picture bullet");
            pictures.AddItem("Picture bullet");
        });
        pages.Page($"WL{++number:00}", "Task list", "Three items with check boxes: the first one checked, the other two empty.", () => {
            WordList list = document.AddList(WordListStyle.Bulleted);
            list.AddTaskItem("Order rope", done: true);
            list.AddTaskItem("Paint the gate");
            list.AddTaskItem("Call the pilot");
        });
        pages.Page($"WL{++number:00}", "Custom levels", "Level 1 reads I., II., level 2 reads A), B), level 3 reads 1. The numbers count on correctly after a lower level.", () => {
            WordList list = document.AddCustomList();
            list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.UpperRomanDot));
            list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.UpperLetterBracket));
            list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.DecimalDot));
            list.AddItem("Roman one");
            list.AddItem("Letter A", 1);
            list.AddItem("Number 1", 2);
            list.AddItem("Letter B", 1);
            list.AddItem("Roman two");
        });
    });

    private static string ListLook(WordListStyle style) => style switch {
        WordListStyle.Bulleted => "Six items with bullets. Each lower level is further to the right and has another bullet shape.",
        WordListStyle.BulletedChars => "Six items with bullet characters. Each lower level is further to the right.",
        WordListStyle.Numbered => "First, second and third item are 1, 2 and 3. The items below the second start at the first number or letter of their level and are further to the right.",
        WordListStyle.ArticleSections => "First, second and third item read Article I., Article II., Article III. The items below read Section 2.01, Section 2.02, and then (a).",
        WordListStyle.Chapters => "First, second and third item read Chapter 1, Chapter 2, Chapter 3. Items below may have no number.",
        WordListStyle.Headings111 => "First, second and third item read 1, 2, 3. The items below the second read 2.1 and 2.2, and the one below them 2.2.1.",
        WordListStyle.Headings111Shifted => "First, second and third item read 1., 2., 3. The items below the second read 2.1. and 2.2., and the one below them 2.2.1., each level further to the right.",
        WordListStyle.HeadingIA1 => "First, second and third item read I., II., III. The items below read A. and B., and the one below them 1.",
        WordListStyle.Heading1ai => "First, second and third item read 1), 2), 3). The items below read a) and b), and the one below them i).",
        WordListStyle.LowerLetterWithBracket => "First, second and third item read a), b), c).",
        WordListStyle.LowerLetterWithDot => "First, second and third item read a., b., c.",
        WordListStyle.UpperLetterWithBracket => "First, second and third item read A), B), C).",
        WordListStyle.UpperLetterWithDot => "First, second and third item read A., B., C.",
        _ => "Six numbered items on three levels."
    };

    private static WordTable Table(WordDocument document, WordTableStyle style) {
        string[,] cells = { { "Berth", "Boat", "Cargo", "Tons" }, { "1", "Osprey", "Timber", "120" }, { "2", "Lantern", "Grain", "340" }, { "3", "Marlin", "Salt", "95" }, { "Total", "", "", "555" } };
        WordTable table = document.AddTable(cells.GetLength(0), cells.GetLength(1), style);
        for (int row = 0; row < cells.GetLength(0); row++)
            for (int column = 0; column < cells.GetLength(1); column++) table.Rows[row].Cells[column].Paragraphs[0].Text = cells[row, column];
        return table;
    }

    private static void Tables(LookBook book) => Document(book, "word-tables.docx", (document, pages) => {
        int number = 0;
        foreach ((string family, string look) in new[] {
            ("GridTable1Light", "thin light grid on all cells, bold header"),
            ("GridTable2", "horizontal lines, light bands on every second row"),
            ("GridTable3", "grid and light bands to the right of the first column, which has neither and is in italics at the right"),
            ("GridTable4", "header with a dark fill and white text, light bands on every second row, full grid"),
            ("GridTable5Dark", "header and first column with a dark fill and white text, all other cells filled"),
            ("GridTable6Colorful", "full grid, colored text, light bands on every second row"),
            ("GridTable7Colorful", "colored text, light bands, first column in italics to the left of a line"),
            ("ListTable1Light", "no vertical lines, bold header, light bands on every second row"),
            ("ListTable2", "horizontal lines only, light bands on every second row"),
            ("ListTable3", "colored outline, header with a dark fill and white text"),
            ("ListTable4", "header with a dark fill and white text, horizontal lines, light bands on every second row"),
            ("ListTable5Dark", "the whole table with a dark fill and white text"),
            ("ListTable6Colorful", "lines above and below, colored text, light bands on every second row"),
            ("ListTable7Colorful", "colored text, first column in italics, light bands on every second row") }) {
            number++;
            pages.Page($"WB{number:00}", $"Table style {family}", $"Three tables in black, blue and orange (accent 2): {look}. The header row differs from the other rows.", () => {
                foreach (string accent in new[] { "", "Accent1", "Accent2" }) {
                    document.AddParagraph(accent.Length == 0 ? "No accent" : accent);
                    Table(document, Enum.Parse<WordTableStyle>(family + accent));
                }
            });
        }
        pages.Page($"WB{++number:00}", "Table options", "The first table has a header row, a total row and a first column that stand out. In the second table those are off, and every second column has a band instead of every second row.", () => {
            WordTable on = Table(document, WordTableStyle.GridTable4Accent1);
            on.FirstRow = true; on.LastRow = true; on.FirstColumn = true; on.BandedRows = true; on.BandedColumns = false;
            document.AddParagraph("");
            WordTable off = Table(document, WordTableStyle.GridTable4Accent1);
            off.FirstRow = false; off.LastRow = false; off.FirstColumn = false; off.BandedRows = false; off.BandedColumns = true;
        });
        pages.Page($"WB{++number:00}", "Merged and split cells", "Top row: one cell across the whole table. Left column below it: one cell three rows high. All other cells are single, and no text is missing or doubled.", () => {
            WordTable table = document.AddTable(4, 3);
            for (int row = 0; row < 4; row++) for (int column = 0; column < 3; column++) table.Rows[row].Cells[column].Paragraphs[0].Text = $"Row {row + 1}, column {column + 1}";
            table.MergeCells(0, 0, 1, 3, keepContent: true);
            table.MergeCells(1, 0, 3, 1, keepContent: true);
        });
        pages.Page($"WB{++number:00}", "Cell borders, fills and alignment", "Four cells of the same height: yellow with text at the top left, blue with white text in the middle, striped with text at the bottom right, and one with a thick red double border.", () => {
            WordTable table = document.AddTable(1, 4);
            table.Rows[0].Height = Cm(3);
            WordTableCell[] cells = table.Rows[0].Cells.ToArray();
            string[] texts = { "Top left", "Middle", "Bottom right", "Red border" };
            for (int index = 0; index < 4; index++) cells[index].Paragraphs[0].Text = texts[index];
            cells[0].FillColor = Gold;
            cells[1].FillColor = Blue;
            cells[1].VerticalAlignment = OfficeTextVerticalAlignment.Center;
            cells[1].Paragraphs[0].Color(White).Alignment(OfficeAlignment.Center);
            cells[2].ShadingPattern = WordShadingPattern.ThinDiagonalStripe;
            cells[2].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
            cells[2].Paragraphs[0].Alignment = OfficeAlignment.Right;
            WordTableCellBorder border = cells[3].Borders;
            border.TopStyle = border.BottomStyle = border.LeftStyle = border.RightStyle = WordBorderStyle.Double;
            border.TopColor = border.BottomColor = border.LeftColor = border.RightColor = Red;
            border.TopSize = border.BottomSize = border.LeftSize = border.RightSize = Pt(3);
        });
        pages.Page($"WB{++number:00}", "Text direction in cells", "Three cells: normal text, text that reads from top to bottom, and text that reads from bottom to top.", () => {
            WordTable table = document.AddTable(1, 3);
            table.Rows[0].Height = Cm(5);
            WordTableCell[] cells = table.Rows[0].Cells.ToArray();
            cells[0].Paragraphs[0].Text = "Normal";
            cells[1].Paragraphs[0].Text = "Top to bottom";
            cells[1].TextDirection = WordTextDirection.TopToBottomRightToLeft;
            cells[2].Paragraphs[0].Text = "Bottom to top";
            cells[2].TextDirection = WordTextDirection.BottomToTopLeftToRight;
        });
        pages.Page($"WB{++number:00}", "Widths and position", "Three tables: one as wide as the text with columns of 20%, 30% and 50%, one of half that width in the center, one of half that width at the right edge.", () => {
            WordTable full = document.AddTable(2, 3);
            full.Width = WordTableWidth.Percent(100);
            double[] shares = { 20, 30, 50 };
            foreach (WordTableRow row in full.Rows) for (int column = 0; column < 3; column++) {
                row.Cells[column].Width = WordTableWidth.Percent(shares[column]);
                row.Cells[column].Paragraphs[0].Text = shares[column] + "%";
            }
            foreach (OfficeAlignment alignment in new[] { OfficeAlignment.Center, OfficeAlignment.Right }) {
                document.AddParagraph("");
                WordTable half = document.AddTable(2, 2);
                half.Width = WordTableWidth.Percent(50);
                half.Alignment = alignment == OfficeAlignment.Center ? OfficeHorizontalAlignment.Center : OfficeHorizontalAlignment.Right;
                half.Rows[0].Cells[0].Paragraphs[0].Text = alignment.ToString();
            }
        });
        pages.Page($"WB{++number:00}", "Nested table", "A table with two cells. The left cell holds another table with four cells, fully inside it.", () => {
            WordTable outer = document.AddTable(1, 2);
            outer.Rows[0].Cells[1].Paragraphs[0].Text = "Outer cell";
            WordTable inner = outer.Rows[0].Cells[0].AddTable(2, 2, WordTableStyle.GridTable4Accent2, true);
            for (int index = 0; index < 4; index++) inner.Rows[index / 2].Cells[index % 2].Paragraphs[0].Text = $"Inner {index + 1}";
        });
        pages.Page($"WB{++number:00}", "Header row on every page", "A table with 60 numbered rows that continues on the next page. The blue header row is repeated at the top of the next page.", () => {
            WordTable table = document.AddTable(61, 2, WordTableStyle.GridTable4Accent1);
            table.RepeatHeaderRow = true;
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Number";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Square";
            for (int row = 1; row <= 60; row++) {
                table.Rows[row].Cells[0].Paragraphs[0].Text = row.ToString();
                table.Rows[row].Cells[1].Paragraphs[0].Text = (row * row).ToString();
            }
        });
    });

    private static void Charts(LookBook book) => Document(book, "word-charts.docx", (document, pages) => {
        int number = 0;
        foreach (ChartSample sample in Samples.Charts()) {
            number++;
            pages.Page($"WC{number:00}", $"Chart: {sample.Name}", sample.Expected, () => {
                WordChart chart = document.AddChart(sample.Type, sample.Data, new OfficeChartOptions { Title = sample.Name, Width = Cm(15), Height = Cm(9) });
                if (!sample.IsOffice2016) chart.Legend(OfficeChartLegendPosition.Right);
            });
        }
        OfficeChartOptions Options(string title) => new() { Title = title, Width = Cm(15), Height = Cm(9) };
        pages.Page($"WC{++number:00}", "Chart options: titles, colors, labels", "A column chart with the axis titles Quarter and Tons, the legend at the bottom, North in green, and a number above every North column.", () => {
            WordChart chart = document.AddChart(OfficeChartType.ColumnClustered, Quarters(), Options("Titles and labels"));
            chart.CategoryAxisTitle("Quarter").ValueAxisTitle("Tons").Legend(OfficeChartLegendPosition.Bottom).SetSeriesColor(0, Green);
            chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd });
        });
        pages.Page($"WC{++number:00}", "Chart options: percentages on a pie", "A pie whose slices carry 40%, 30%, 20% and 10%. The first slice is red and pulled out of the pie.", () => {
            var data = new OfficeChartData(new[] { "Rent", "Salaries", "Travel", "Software" }, new[] { new OfficeSeries("Cost", new[] { 40d, 30, 20, 10 }) { PointExplosions = new[] { 20, 0, 0, 0 } } });
            WordChart chart = document.AddChart(OfficeChartType.Pie, data, Options("Percentages"));
            chart.DataLabels(new OfficeChartDataLabelTemplate { ShowPercent = true, ShowValue = false });
            chart.SetPieSliceColor(0, Red);
        });
        pages.Page($"WC{++number:00}", "Combined column and line", "Blue columns for Tons, and an orange line for Price that uses its own axis at the right (0 to about 6).", () =>
            document.AddChart(OfficeChartType.ColumnClustered, Combined(), Options("Tons and price")).Legend(OfficeChartLegendPosition.Bottom));
        pages.Page($"WC{++number:00}", "Trend line", "A scatter chart with five dots and a dashed or solid straight trend line through them, with its equation.", () => {
            var data = new OfficeChartData(new[] { "1", "2", "3", "4", "5" }, new[] { new OfficeSeries("Trial", new[] { 2d, 4.5, 5.5, 8.5, 10 }) {
                XValues = new[] { 1d, 2, 3, 4, 5 }, ShowMarkers = true, ConnectLine = false,
                Trendline = new OfficeChartTrendline(OfficeChartTrendlineType.Linear, displayEquation: true, color: Red) } });
            document.AddChart(OfficeChartType.Scatter, data, Options("Trend"));
        });
        pages.Page($"WC{++number:00}", "Chart options: one labelled point", "Only the Q3 column of North has a label, and it is just its number. The other columns have none.", () =>
            document.AddChart(OfficeChartType.ColumnClustered, Quarters(), Options("One label")).SetSeriesDataLabels(0, 2, new OfficeChartDataLabelTemplate { ShowValue = true }));
    });

    internal static OfficeChartData Combined() => new(new[] { "Q1", "Q2", "Q3", "Q4" }, new[] {
        new OfficeSeries("Tons", new[] { 420d, 510, 480, 620 }) { ChartType = OfficeChartType.ColumnClustered, Color = Blue },
        new OfficeSeries("Price", new[] { 3.2d, 3.9, 5.1, 4.4 }) { ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary, Color = Orange }
    });

    private static void Drawings(LookBook book) => Document(book, "word-drawings.docx", (document, pages) => {
        pages.Page("WD01", "Preset shapes", "Twelve light blue shapes with a navy outline, each the shape its name says: rectangle, rounded rectangle, ellipse, triangle, diamond, hexagon, right arrow, five-pointed star, heart, cloud, cube and smiley.", () => {
            foreach (OfficePresetShapeType type in new[] { OfficePresetShapeType.Rectangle, OfficePresetShapeType.RoundRectangle, OfficePresetShapeType.Ellipse, OfficePresetShapeType.Triangle,
                OfficePresetShapeType.Diamond, OfficePresetShapeType.Hexagon, OfficePresetShapeType.RightArrow, OfficePresetShapeType.Star5, OfficePresetShapeType.Heart, OfficePresetShapeType.Cloud,
                OfficePresetShapeType.Cube, OfficePresetShapeType.SmileyFace })
                document.AddParagraph(type + " ").AddShape(type, Cm(2.6), Cm(1.1), new WordShapeOptions { FillColor = Pale, StrokeColor = Navy, StrokeWidth = Pt(1.5) });
        });
        pages.Page("WD02", "Older (VML) shapes", "The same look as WD01 for four shapes: rectangle, rounded rectangle, ellipse and a line, light blue with a navy outline.", () => {
            foreach (OfficePresetShapeType type in new[] { OfficePresetShapeType.Rectangle, OfficePresetShapeType.RoundRectangle, OfficePresetShapeType.Ellipse })
                document.AddParagraph(type + " ").AddShape(type, Cm(4), Cm(2), new WordShapeOptions { FillColor = Pale, StrokeColor = Navy, StrokeWidth = Pt(1.5), Vml = true });
            document.AddParagraph("Line ").AddLine(Pt(0), Pt(0), Cm(5), Pt(0), Navy, Pt(3));
        });
        pages.Page("WD03", "Rotated shape and group", "An orange rectangle turned by 30 degrees, and below it a group of a blue rectangle, a green ellipse and an orange triangle side by side.", () => {
            document.AddParagraph("");
            document.AddParagraph("");
            document.AddParagraph("").AddShape(OfficePresetShapeType.Rectangle, Cm(5), Cm(2), new WordShapeOptions { FillColor = Orange }).Rotation = 30;
            document.AddParagraph("");
            document.AddParagraph("");
            document.AddParagraph("").AddShapeGroup(new[] {
                new WordShapeGroupItem(OfficePresetShapeType.Rectangle, Cm(0), Cm(0), Cm(3), Cm(2)) { FillColor = Blue },
                new WordShapeGroupItem(OfficePresetShapeType.Ellipse, Cm(4), Cm(0), Cm(3), Cm(2)) { FillColor = Green },
                new WordShapeGroupItem(OfficePresetShapeType.Triangle, Cm(8), Cm(0), Cm(3), Cm(2)) { FillColor = Orange }
            });
        });
        pages.Page("WD04", "Text boxes", "Two boxes with text. The first stands between two paragraphs, the second is yellow at the right and the paragraph flows around it.", () => {
            document.AddParagraph("Above the box.");
            WordTextBox own = document.AddTextBox("Box in its own line", new WordTextBoxOptions { Wrapping = WordTextWrapping.TopAndBottom });
            own.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
            own.VerticalPositionOffset = Pt(0);
            document.AddParagraph("Below the box.");
            WordTextBox side = document.AddTextBox("Yellow box at the right", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
            side.FillColor = Gold;
            side.Width = Cm(5);
            side.Height = Cm(3);
            side.HorizontalAlignment = WordHorizontalPlacement.Right;
            side.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
            side.VerticalPositionOffset = Pt(0);
            document.AddParagraph(Filler + Filler + Filler + Filler);
        });
        pages.Page("WD05", "Word art", "Four lines of large decorated text: straight orange, bent upwards in an arc, a wave, and a triangle shape. Each has a navy outline.", () => {
            foreach (WordTextWarp warp in new[] { WordTextWarp.None, WordTextWarp.ArchUp, WordTextWarp.Wave, WordTextWarp.Triangle })
                document.AddParagraph("").AddWordArt($"Harbour {warp}", new WordArtOptions { FillColor = Orange, OutlineColor = Navy, OutlineWidth = Pt(1), FontSize = Pt(36), Bold = true, Warp = warp, Shadow = warp == WordTextWarp.None });
        });
        pages.Page("WD06", "Picture: plain, cropped, turned, mirrored", $"Four pictures. The plain one is {PictureLook}. The second shows only the left half (red over blue). The third is turned by 20 degrees. The fourth is mirrored, with green at the top left.", () => {
            document.AddImage(Picture(), Cm(6), Cm(3.75));
            WordImage crop = document.AddImage(Picture(), Cm(3), Cm(3.75));
            crop.Crop = new OfficeImageSourceCrop(0, 0, 0.5, 0);
            document.AddImage(Picture(), Cm(5), Cm(3.1)).Rotation = 20;
            document.AddImage(Picture(), Cm(5), Cm(3.1)).HorizontalFlip = true;
        });
        pages.Page("WD07", "Picture effects", "Five small pictures: normal colors, shades of gray, half transparent, brighter, and only two colors (navy to pale blue).", () => {
            document.AddImage(Picture(), Cm(4.5), Cm(2.8));
            document.AddImage(Picture(), Cm(4.5), Cm(2.8)).Grayscale = true;
            document.AddImage(Picture(), Cm(4.5), Cm(2.8)).Opacity = 0.5;
            document.AddImage(Picture(), Cm(4.5), Cm(2.8)).LuminanceBrightness = 40;
            WordImage duo = document.AddImage(Picture(), Cm(4.5), Cm(2.8));
            duo.DuotoneColor1 = Navy;
            duo.DuotoneColor2 = Pale;
        });
        pages.Page("WD08", "Text around pictures", "First a picture at the left with text flowing at its right side. Then a picture that lies behind the text, so the text runs across it.", () => {
            document.AddImage(Picture(), Cm(5), Cm(3.1), new WordImageOptions { Wrapping = WordTextWrapping.Square });
            document.AddParagraph(Filler + Filler + Filler + Filler + Filler);
            document.AddParagraph("");
            document.AddImage(Picture(), Cm(7), Cm(4.4), new WordImageOptions { Wrapping = WordTextWrapping.BehindText });
            document.AddParagraph(Filler + Filler + Filler + Filler);
        });
        int code = 8;
        foreach (OfficeDiagramKind kind in new[] { OfficeDiagramKind.Process, OfficeDiagramKind.Hierarchy, OfficeDiagramKind.Cycle, OfficeDiagramKind.PictureOrgChart, OfficeDiagramKind.ContinuousBlockProcess }) {
            string[] labels = SmartArtLabels(kind);
            pages.Page($"WD{++code:00}", $"SmartArt: {kind}", $"A {kind} diagram with exactly these labels: {string.Join(", ", labels)}. Each label is visible inside a shape, and the shapes have colors.", () => {
                WordSmartArt art = document.AddSmartArt(kind);
                if (art.CanModifyNodes) {
                    art.ClearNodes();
                    foreach (string label in labels) art.AddNode(label);
                } else art.ReplaceTexts(labels);
            });
        }
    });

    /// <summary>One label for each shape. Some layouts have a fixed number of shapes, the others get four.</summary>
    private static string[] SmartArtLabels(OfficeDiagramKind kind) {
        string[] all = { "Plan", "Build", "Check", "Ship", "Sell", "Support", "Review", "Repair", "Store", "Close" };
        using WordDocument probe = WordDocument.Create(new MemoryStream());
        WordSmartArt art = probe.AddSmartArt(kind);
        return all.Take(art.CanModifyNodes ? 4 : art.NodeCount).ToArray();
    }

    private static void Layout(LookBook book) => Document(book, "word-layout.docx", (document, pages) => {
        void Fill(int times) { for (int index = 0; index < times; index++) document.AddParagraph(Filler + Filler); }
        WordSection section = document.Sections[0];
        pages.Page("WP01", "Header and footer", "Header: \"Harbour log\" at the left and a small four-colored picture. Footer: a page number in the form 1 of N. A header line is under the header text.", () => {
            WordParagraph header = section.PageSetup.Header.AddParagraph("Harbour log ");
            header.AddImage(Picture(64, 40), Cm(1.6), Cm(1));
            header.Borders.BottomStyle = WordBorderStyle.Single;
            header.Borders.BottomSize = Pt(1);
            section.PageSetup.Footer.AddParagraph("").AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true, Separator = " of " });
            Fill(2);
        });
        pages.Page("WP02", "Two columns with a line", "The text below this caption is in two columns of the same width with a vertical line between them. The caption is in the left column.", () => Fill(8), () => {
            section = pages.NextSection();
            section.ColumnCount = 2;
            section.ColumnsSpace = Cm(1.2);
            section.HasColumnSeparator = true;
        });
        pages.Page("WP03", "Three columns of different width", "Three columns: a narrow one (3 cm), a medium one (5 cm) and a wide one (6 cm).", () => Fill(8), () => {
            section = pages.NextSection();
            section.HasColumnSeparator = false;
            section.ColumnDefinitions = new[] { new WordSectionColumn(Cm(3), Cm(1)), new WordSectionColumn(Cm(5), Cm(1)), new WordSectionColumn(Cm(6)) };
        });
        pages.Page("WP04", "Landscape page", "This page is wider than it is high. The text runs over the whole width in one column.", () => Fill(3), () => {
            section = pages.NextSection();
            section.ColumnDefinitions = Array.Empty<WordSectionColumn>();
            section.ColumnCount = 1;
            section.PageSetup.Orientation = OfficePageOrientation.Landscape;
        });
        pages.Page("WP05", "Page border", "A portrait page with a double blue border around the page. The border is on this page only.", () => Fill(2), () => {
            section = pages.NextSection();
            section.PageSetup.Orientation = OfficePageOrientation.Portrait;
            WordBorders border = section.Borders;
            border.TopStyle = border.BottomStyle = border.LeftStyle = border.RightStyle = WordBorderStyle.Double;
            border.TopColor = border.BottomColor = border.LeftColor = border.RightColor = Blue;
            border.TopSize = border.BottomSize = border.LeftSize = border.RightSize = Pt(3);
            border.TopSpace = border.BottomSpace = border.LeftSpace = border.RightSpace = Pt(24);
        });
        pages.Page("WP06", "Page border made of pictures", "A border of small apples around the page.", () => Fill(2), () => {
            section = pages.NextSection();
            WordBorders border = section.Borders;
            border.TopStyle = border.BottomStyle = border.LeftStyle = border.RightStyle = WordBorderStyle.Apples;
            border.TopSize = border.BottomSize = border.LeftSize = border.RightSize = Pt(20);
            border.TopSpace = border.BottomSpace = border.LeftSpace = border.RightSpace = Pt(12);
        });
        pages.Page("WP07", "Line numbers", "Every fifth line of the text has its number in the left margin. The page has no border.", () => Fill(6), () => {
            section = pages.NextSection();
            section.Borders(WordBorder.None);
            section.LineNumbering.Enabled = true;
            section.LineNumbering.CountBy = 5;
            section.LineNumbering.Restart = WordLineNumberRestart.NewSection;
        });
        pages.Page("WP08", "Vertical centering", "The caption and the text stand in the middle of the page, with the same empty space above and below.", () => Fill(1), () => {
            section = pages.NextSection();
            section.LineNumbering.Enabled = false;
            section.VerticalAlignment = OfficeSectionVerticalAlignment.Center;
        });
    });

    private static void PageNumbers(LookBook book) {
        Document(book, "word-first-even-odd.docx", (document, pages) => {
            void Fill(int times) { for (int index = 0; index < times; index++) document.AddParagraph(Filler + Filler); }
            pages.Page("WP09", "First, even and odd pages", "Three pages with different headers: FIRST PAGE, then EVEN PAGE or ODD PAGE, whichever fits the page number that the footer shows.", () => { Fill(1); document.AddPageBreak(); Fill(1); document.AddPageBreak(); Fill(1); }, () => {
                WordSection section = pages.NextSection();
                section.PageSetup.DifferentFirstPage = true;
                section.PageSetup.DifferentOddAndEvenPages = true;
                section.PageSetup.FirstPageHeader.AddParagraph("FIRST PAGE");
                section.PageSetup.EvenPageHeader.AddParagraph("EVEN PAGE");
                section.PageSetup.Header.AddParagraph("ODD PAGE");
                foreach (WordFooter footer in new[] { section.PageSetup.FirstPageFooter, section.PageSetup.EvenPageFooter, section.PageSetup.Footer })
                    footer.AddParagraph("Page ").AddPageNumber(new WordPageNumberOptions());
            });
        });
        int number = 0;
        foreach (WordPageNumberStyle style in Enum.GetValues<WordPageNumberStyle>()) {
            number++;
            Document(book, $"word-page-numbers/number-{number:00}-{style.ToString().ToLowerInvariant()}.docx", (document, pages) =>
                pages.Page($"WN{number:00}", $"Page number style {style}", $"{NumberPlace(style)} shows the page number 1 in the design \"{style}\", complete and inside the page.", () => {
                    document.AddParagraph(Filler);
                    document.Sections[0].PageSetup.Footer.AddPageNumber(new WordPageNumberOptions { Style = style });
                }));
        }
    }

    private static void Watermarks(LookBook book) {
        void One(string file, string code, string title, string expected, WordWatermarkOptions options) => Document(book, file, (document, pages) =>
            pages.Page(code, title, expected, () => {
                document.Sections[0].AddWatermark(options);
                for (int index = 0; index < 5; index++) document.AddParagraph(Filler + Filler);
            }));
        One("word-watermark-diagonal.docx", "WW01", "Diagonal text watermark", "Large pale gray word DRAFT from the bottom left to the top right, behind the text.", new WordWatermarkOptions { Text = "DRAFT" });
        One("word-watermark-level.docx", "WW02", "Level red watermark", "Pale red word SAMPLE, level, in the middle of the page behind the text.",
            new WordWatermarkOptions { Text = "SAMPLE", Color = Red, Rotation = 0, Opacity = 0.4 });
        One("word-watermark-picture.docx", "WW03", "Picture watermark", $"One large pale picture behind the text ({PictureLook}).", new WordWatermarkOptions { ImageBytes = Picture() });
    }

    private static void SectionWatermarks(LookBook book) => Document(book, "word-watermark-sections.docx", (document, pages) =>
        pages.Page("WW04", "Watermarks of two sections", "Eight pages. Pages 1 to 4 show the pale word DRAFT, pages 5 and 6 the pale word FINAL, and pages 7 and 8 no watermark. Page 1 has the header \"Cover\", even pages \"Even page\", the others \"Harbour book\".", () => {
            WordSection first = document.Sections[0];
            first.PageSetup.DifferentFirstPage = true;
            first.PageSetup.DifferentOddAndEvenPages = true;
            first.PageSetup.FirstPageHeader.AddParagraph("Cover");
            first.PageSetup.EvenPageHeader.AddParagraph("Even page");
            first.PageSetup.Header.AddParagraph("Harbour book");
            document.AddParagraph(Filler);
            for (int index = 0; index < 3; index++) {
                document.AddPageBreak();
                document.AddParagraph(Filler);
            }
            WordSection second = NextSection();
            NextSection();
            first.AddWatermark(new WordWatermarkOptions { Text = "DRAFT" });
            second.AddWatermark(new WordWatermarkOptions { Text = "FINAL" });

            WordSection NextSection() {
                WordSection section = document.AddSection(WordSectionBreakType.NextPage);
                section.PageSetup.DifferentFirstPage = false;
                document.AddParagraph(Filler);
                document.AddPageBreak();
                document.AddParagraph(Filler);
                return section;
            }
        }));

    private static void Controls(LookBook book) => Document(book, "word-controls.docx", (document, pages) => {
        pages.Page("WF01", "Content controls", "Six lines: a checked box, an empty box, a drop-down list, a combo box that shows Medium, a date 4 May 2026 in some form, and a plain text control that shows Osprey. A click on each shows its frame, and the lists open.", () => {
            document.AddParagraph("Checked ").AddCheckBox(true, "Checked", "checked");
            document.AddParagraph("Empty ").AddCheckBox(false, "Empty", "empty");
            document.AddParagraph("Drop-down ").AddDropDownList(new[] { "Red", "Green", "Blue" }, "Color", "color");
            document.AddParagraph("Combo ").AddComboBox(new[] { "Small", "Medium", "Large" }, "Size", "size", "Medium");
            document.AddParagraph("Date ").AddDatePicker(new DateTime(2026, 5, 4), "Arrival", "arrival");
            document.AddParagraph("Text ").AddStructuredDocumentTag("Osprey", "Boat", "boat");
        });
        pages.Page("WF02", "Picture and repeating controls", "A picture in a control, and a repeating section with the three items Rope, Paint and Oil. A plus sign appears at the end of a selected item.", () => {
            string path = Path.Combine(Path.GetTempPath(), $"office-look-{Guid.NewGuid():N}.png");
            File.WriteAllBytes(path, Picture());
            try {
                document.AddParagraph("").AddPictureControl(path, Cm(5), Cm(3.1), "Photo", "photo");
            } finally {
                File.Delete(path);
            }
            document.AddRepeatingSection("Supplies", "Supplies", "supplies").TextItems(new[] { "Rope", "Paint", "Oil" });
        });
        pages.Page("WF03", "Older form fields", "A gray text field, a check box and a drop-down field that shows Crew, each after its name.", () => {
            document.AddParagraph("Name ").AddFormField(WordFormFieldType.Text, "Name");
            document.AddParagraph("Member ").AddFormField(WordFormFieldType.CheckBox, "Member");
            document.AddParagraph("Group ").AddFormField(WordFormFieldType.DropDown, "Group").Items = new[] { "Crew", "Guest", "Office" };
        });
        pages.Page("WF04", "Embedded workbook", "An icon or preview of an Excel workbook. A double-click opens it with the value 42 in A1.", () => {
            string folder = Directory.CreateTempSubdirectory("office-look-").FullName;
            try {
                string workbook = Path.Combine(folder, "numbers.xlsx"), icon = Path.Combine(folder, "icon.png");
                using (var excel = OfficeIMO.Excel.ExcelDocument.Create(workbook)) {
                    excel.AddSheet("Numbers").SetValues(new (int, int, object)[] { (1, 1, 42) });
                    excel.Save();
                }
                File.WriteAllBytes(icon, Picture(64, 64));
                document.AddEmbeddedObject(workbook, new WordEmbeddedObjectOptions { IconPath = icon });
            } finally {
                Directory.Delete(folder, recursive: true);
            }
        });
        pages.Page("WF05", "Embedded HTML", "The heading \"From HTML\", a sentence with a bold word, and a list with two bullets, as normal Word text.", () =>
            document.AddEmbeddedFragment("<html><body><h1>From HTML</h1><p>One <b>bold</b> word.</p><ul><li>First</li><li>Second</li></ul></body></html>", WordAlternativeFormatImportPartType.Html));
    });

    private static void Equations(LookBook book) => Document(book, "word-equations.docx", (document, pages) => {
        int number = 0;
        foreach ((string title, string latex, string look) in new[] {
            ("Fraction and root", @"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}", "The formula for a quadratic equation: x equals a fraction with a root over its upper part only."),
            ("Sum and integral", @"\sum_{i=1}^{n} i^2+\int_{0}^{1} x^2 dx", "A large sum sign with i=1 below and n above, then an integral sign with 0 and 1 at its ends."),
            ("Matrix", @"\begin{pmatrix}1&2\\3&4\end{pmatrix}", "Two rows and two columns (1 2 / 3 4) between round brackets as high as both rows."),
            ("Scripts and Greek", @"\alpha_i^2+\beta_{n+1}=\sqrt[3]{\gamma}", "Greek letters with raised and lowered parts, and a cube root with a small 3."),
            ("Accents and functions", @"\hat{x}+\bar{y}+\sin(\theta)", "x with a hat, y with a bar, and an upright sin before theta in brackets.") }) {
            number++;
            pages.Page($"WQ{number:00}", $"Equation: {title}", look + " It is set in a math font, and a click shows the equation frame.", () => document.AddEquation(OfficeMathMarkup.FromLatex(latex)));
        }
        pages.Page($"WQ{++number:00}", "Equation inside a line", "A sentence with a small fraction one half in the middle of the line, on the same base line as the words.", () => {
            WordParagraph line = document.AddParagraph("Fill the tank to ");
            line.AddEquation(OfficeMath.Fraction(OfficeMath.Number("1"), OfficeMath.Number("2")));
            line.AddText(" of its height.");
        });
    });

    private static void References(LookBook book) {
        void Chapters(WordDocument document) {
            foreach (string chapter in new[] { "Arrivals", "Cargo", "Departures" }) {
                document.AddPageBreak();
                document.AddHeading(chapter, 1);
                document.AddParagraph(Filler + Filler);
                document.AddHeading(chapter + " in winter", 2);
                document.AddParagraph(Filler);
            }
        }
        int number = 0;
        foreach (WordTableOfContentsStyle style in Enum.GetValues<WordTableOfContentsStyle>()) {
            number++;
            Document(book, $"word-contents-{number}.docx", (document, pages) => pages.Page($"WR{number:00}", $"Table of contents, {style}",
                "A contents title and six entries (Arrivals, Cargo, Departures, each with \"in winter\" indented below), with dots to the page numbers 2, 3 and 4 at the right edge. No message that the table is empty. Word may ask on opening whether to update the fields.", () => {
                    WordTableOfContents contents = document.AddTableOfContents(style);
                    Chapters(document);
                    contents.Refresh();
                }));
        }
        Document(book, "word-references.docx", (document, pages) => {
            pages.Page("WR10", "Footnotes and endnotes", "Two raised numbers in the text with notes 1 and 2 under a short line at the bottom of this page, and a raised i whose note is at the end of the document.", () => {
                document.AddParagraph("The tide table is new").AddFootnote("Printed in March.");
                document.AddParagraph("The gate is old").AddFootnote("Built in 1911.");
                document.AddParagraph("The bell is older").AddEndnote("Cast in 1802.");
            });
            pages.Page("WR11", "Captions and cross-references", "\"Figure 1\" with a text under the picture, \"Table 1\" with a text above the table, and a sentence that names the bookmark text Osprey.", () => {
                WordImage picture = document.AddImage(Picture(), Cm(5), Cm(3.1));
                document.AddCaption(picture, new WordCaptionOptions { Label = "Figure", Text = "The four quarters", Position = WordCaptionPosition.Below });
                WordTable table = Table(document, WordTableStyle.TableGrid);
                document.AddCaption(table, new WordCaptionOptions { Label = "Table", Text = "Boats and cargo", Position = WordCaptionPosition.Above });
                document.AddParagraph("Osprey").AddBookmark("Boat");
                document.AddParagraph("The first boat was: ").AddCrossReference("Boat", WordCrossReferenceType.Bookmark);
                document.UpdateFields();
            });
            pages.Page("WR14", "Bookmarks around text", "Two lines: \"The Osprey is ready.\" and \"Boat: Osprey\". In Insert > Bookmark, \"Ship\" and Go To selects the word Osprey. After typing another name over the middle of that word and pressing F9 in the second line, the second line shows the new name.", () => {
                WordParagraph line = document.AddParagraph("The ");
                line.AddText("Osprey").AddBookmark("Ship");
                line.AddText(" is ready.");
                document.AddParagraph("Boat: ").AddCrossReference("Ship", WordCrossReferenceType.Bookmark);
                document.UpdateFields();
            });
            pages.Page("WR12", "Fields", "Five lines that each end with a value: page number, page count, today's date, the title \"Harbour book\" and the author \"Robin Vale\". No line ends empty or with an error text.", () => {
                document.Properties.Title = "Harbour book";
                document.Properties.Author = "Robin Vale";
                document.AddParagraph("Page: ").AddField(WordFieldType.Page);
                document.AddParagraph("Pages: ").AddField(WordFieldType.NumPages);
                document.AddParagraph("Date: ").AddField(WordFieldType.Date);
                document.AddParagraph("Title: ").AddField(WordFieldType.Title);
                document.AddParagraph("Author: ").AddField(WordFieldType.Author);
                document.UpdateFields();
            });
            pages.Page("WR13", "Citation and bibliography", "A sentence that ends with a citation in brackets such as (Robin Vale, 2024), and below it a list with the source \"Tides of the North\".", () => {
                document.AddBibliographySource(new WordBibliographySource("Vale24", WordBibliographySourceType.Book) { Author = "Robin Vale", Title = "Tides of the North", Year = "2024" });
                document.AddParagraph("The tide is late in May ").AddCitation("Vale24");
                document.AddField(WordFieldType.Bibliography);
                document.UpdateFields();
            });
        });
    }

    private static void Backgrounds(LookBook book) {
        Document(book, "word-background-color.docx", (document, pages) => pages.Page("WG01", "Page color", "In Print Layout the whole page is light blue.", () => {
            document.Background.Color = Pale;
            document.AddParagraph(Filler);
        }));
        Document(book, "word-background-picture.docx", (document, pages) => pages.Page("WG02", "Page picture", $"In Print Layout the page has the picture as its background ({PictureLook}), repeated or stretched.", () => {
            document.Background.Image(Picture());
            document.AddParagraph(Filler);
        }));
        Document(book, "word-theme.docx", (document, pages) => pages.Page("WG03", "Document theme", "The headings and the table use the colors and fonts of the chosen theme, not the default blue. The font is the same in all headings.", () => {
            document.ApplyTheme(Theme());
            document.AddHeading("First heading", 1);
            document.AddHeading("Second heading", 2);
            document.AddParagraph(Filler);
            Table(document, WordTableStyle.GridTable4Accent1);
        }));
    }

    // Some designs stand at a fixed place, whichever header or footer holds them.
    private static string NumberPlace(WordPageNumberStyle style) => style switch {
        WordPageNumberStyle.Brackets2 or WordPageNumberStyle.Circle => "The top of the page, in the middle,",
        WordPageNumberStyle.VeryLarge or WordPageNumberStyle.VerticalOutline2 => "The top right of the page",
        WordPageNumberStyle.VerticalOutline1 => "The top left of the page",
        _ => "The footer",
    };

    // The fields that each cover design has besides the title.
    private static string CoverFields(WordCoverPageTemplate template) => template switch {
        WordCoverPageTemplate.Banded or WordCoverPageTemplate.Element => "the author \"Robin Vale\"",
        WordCoverPageTemplate.Grid or WordCoverPageTemplate.SliceLight or WordCoverPageTemplate.SliceDark => "the subtitle \"Log of the year\"",
        _ => "the subtitle \"Log of the year\" and the author \"Robin Vale\"",
    };

    internal static OfficeTheme Theme() => OfficeTheme.Boardroom;

    private static void Covers(LookBook book) {
        int number = 0;
        foreach (WordCoverPageTemplate template in Enum.GetValues<WordCoverPageTemplate>()) {
            number++;
            string file = $"word-covers/cover-{number:00}-{template.ToString().ToLowerInvariant()}.docx";
            LookPage page = book.Add(file, $"WV{number:00}", $"Cover page {template}",
                $"Page 1 is a designed cover with colored areas, the title \"Harbour book\" and {CoverFields(template)}. Nothing overlaps, no text is cut off, and it is one page. Page 2 has this caption.");
            book.Try(page, () => {
                using WordDocument document = WordDocument.Create(book.PathFor(file));
                document.Properties.Title = "Harbour book";
                document.Properties.Subject = "Log of the year";
                document.Properties.Author = "Robin Vale";
                document.Properties.Category = "Harbour work";
                document.CoverPageProperties.CompanyAddress = "1 Quay Street, Exampleton";
                document.CoverPageProperties.CompanyEmail = "office@example.com";
                document.ApplicationProperties.Company = "Example Harbour";
                document.CoverPageProperties.PublishDate = "2026-05-04";
                document.CoverPageProperties.Abstract = "All arrivals and departures in one place.";
                document.AddCoverPage(template); // Each template ends with its own page break.
                Caption(document, page);
                document.Save();
            });
        }
    }
}
