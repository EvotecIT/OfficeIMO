using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

/// <summary>Formatting that ordinary documents rely on and that the target format stores differently.</summary>
public class RtfFormattingConversionTests {
    // A red bold Symbol bullet, then a blue zero-padded number.
    private const string Lists = @"{\rtf1\ansi\deff0{\fonttbl{\f0\fswiss Arial;}{\f3\froman\fcharset2 Symbol;}}{\colortbl;\red192\green0\blue0;\red0\green0\blue192;}
{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc23\leveljc0\levelfollow0\levelstartat1{\leveltext\'01\u-3913 ?;}{\levelnumbers;}\f3\b\cf1\fi-360\li720}\listid1}
{\list\listtemplateid2{\listlevel\levelnfc22\leveljc0\levelfollow0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}\cf2\fi-360\li720}\listid2}}
{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}{\listoverride\listid2\listoverridecount0\ls2}}
\pard\ls1\ilvl0\fi-360\li720\f0\fs22 Bulleted\par
\pard\ls2\ilvl0\fi-360\li720 Numbered\par}";

    [Fact]
    public void ListMarkersKeepTheirCharacterColourAndNumberFormat() {
        RtfDocument source = RtfDocument.Parse(Lists);

        using WordDocument word = source.ToWord();
        RtfDocument returned = RtfDocument.Parse(word.ToRtf().ToRtf());
        RtfListLevel[] levels = returned.ListDefinitions.Select(item => item.Levels[0]).ToArray();
        RtfRun bullet = Assert.Single(levels, level => level.Kind == RtfListKind.Bullet).MarkerFormat;
        Assert.True(bullet.DirectBold);
        Assert.Equal("Symbol", returned.Fonts.Single(font => font.Id == bullet.FontId).Name);
        Assert.Equal(192, returned.GetColor(bullet.ForegroundColorIndex!.Value)!.Red);
        RtfListLevel number = Assert.Single(levels, level => level.NumberFormat == 22);
        Assert.Equal(192, returned.GetColor(number.MarkerFormat.ForegroundColorIndex!.Value)!.Blue);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(source.ToPdf(PortableOptions()).ToBytes());
        string text = pdf.GetPage(1).Text;
        Assert.Contains("\u2022", text, StringComparison.Ordinal);
        Assert.Contains("01.", text, StringComparison.Ordinal);

        string html = source.ToHtml();
        Assert.Contains("\u2022", System.Net.WebUtility.HtmlDecode(html), StringComparison.Ordinal);
        Assert.Contains("font-weight:bold", html, StringComparison.Ordinal);
        Assert.DoesNotContain("\uF0B7", html, StringComparison.Ordinal);
    }

    [Fact]
    public void WordTableStylesBecomeCellAndTextFormatting() {
        using WordDocument word = WordDocument.Create();
        WordPartXml.EditStyles(word, styles => styles.Append(new W.Style(
            new W.StyleName { Val = "Report" },
            new W.TableStyleProperties(
                new W.RunPropertiesBaseStyle(new W.Bold(), new W.Color { Val = "FFFFFF" }),
                new W.TableStyleConditionalFormattingTableCellProperties(new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = "1F3864" },
                    new W.TableCellMargin(new W.LeftMargin { Width = "720", Type = W.TableWidthUnitValues.Dxa }))) {
                Type = W.TableStyleOverrideValues.FirstRow
            }) { Type = W.StyleValues.Table, StyleId = "Report" }));
        WordTable table = word.AddTable(2, 1);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Header";
        table.Rows[1].Cells[0].Paragraphs[0].Text = "Body";
        table.Edit(xml => xml.GetFirstChild<W.TableProperties>()!.TableStyle = new W.TableStyle { Val = "Report" });

        RtfDocument rtf = RtfDocument.Parse(word.ToRtf().ToRtf());

        RtfTable converted = Assert.Single(rtf.Blocks.OfType<RtfTable>());
        RtfTableCell header = converted.Rows[0].Cells[0];
        Assert.Equal(0x64, rtf.GetColor(header.BackgroundColorIndex!.Value)!.Blue);
        RtfRun headerText = Assert.Single(header.Paragraphs).Runs.Single(run => run.Text == "Header");
        Assert.True(headerText.Bold);
        Assert.Equal(0xFF, rtf.GetColor(headerText.ForegroundColorIndex!.Value)!.Red);
        Assert.Null(converted.Rows[1].Cells[0].BackgroundColorIndex);
        Assert.Equal(new int?[] { 720, 108 }, converted.Rows.Select(row => row.Cells[0].PaddingLeftTwips ?? row.PaddingLeftTwips ?? row.CellGapTwips));
        Assert.False(Assert.Single(converted.Rows[1].Cells[0].Paragraphs).Runs.Single(run => run.Text == "Body").Bold);
    }

    [Fact]
    public void ClearedWordTabStopsStayCleared() {
        using WordDocument word = WordDocument.Create();
        WordPartXml.EditStyles(word, styles => styles.Append(new W.Style(
            new W.StyleName { Val = "Tabbed" },
            new W.StyleParagraphProperties(new W.Tabs(
                new W.TabStop { Val = W.TabStopValues.Right, Position = 2880 },
                new W.TabStop { Val = W.TabStopValues.Right, Position = 4320 }))) { Type = W.StyleValues.Paragraph, StyleId = "Tabbed" }));
        WordParagraph paragraph = word.AddParagraph("A").StyleId("Tabbed");
        paragraph.Edit(xml => xml.ParagraphProperties!.AddChild(new W.Tabs(new W.TabStop { Val = W.TabStopValues.Clear, Position = 2880 }), true));

        RtfDocument rtf = RtfDocument.Parse(word.ToRtf().ToRtf());

        Assert.Equal(4320, Assert.Single(rtf.ResolveParagraphFormatting(Assert.Single(rtf.Paragraphs)).TabStops).PositionTwips);
    }

    [Fact]
    public void PdfDrawsParagraphBordersShadingAndCapitals() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;\red0\green112\blue192;}
\paperw12240\paperh15840\margl1440\margr1440\pard\brdrb\brdrs\brdrw20\brsp80\brdrcf2\cbpat1\fs24 Framed\par
\pard\plain\fs24\caps capitals\caps0  {\expndtw60 wide} wide\par}");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());
        var page = pdf.GetPage(1);

        Assert.Contains(page.Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() is var fill && fill.r > 0.99 && Math.Abs(fill.b - 0.8) < 0.01);
        var words = page.GetWords().ToArray();
        Assert.Contains(words, word => word.Text == "CAPITALS");
        var framed = Assert.Single(words, word => word.Text == "Framed");
        Assert.Contains(page.Paths, path => path.GetBoundingRectangle() is { } line && line.Width > 460 && line.Height < 2 && line.Top < framed.BoundingBox.Bottom);
        var letters = page.Letters.Where(letter => letter.Value == "w").Select(letter => letter.StartBaseLine.X).ToArray();
        var ends = page.Letters.Where(letter => letter.Value == "e" && letter.StartBaseLine.X > letters[0]).Select(letter => letter.StartBaseLine.X).ToArray();
        Assert.Equal(9D, ends[0] - letters[0] - (ends[1] - letters[1]), 1);
    }

    [Fact]
    public void RowsWithDifferentCellEdgesShareOneGrid() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\paperw12240\paperh15840\margl1440\margr1440
\trowd\trgaph0\cellx2000\cellx6000\intbl A\cell B\cell\row
\trowd\trgaph0\cellx4000\cellx6000\intbl C\cell D\cell\row\pard\par}");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());
        double Left(string text) => Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == text).StartBaseLine.X;
        Assert.Equal(100D, Left("B") - Left("A"), 1);
        Assert.Equal(200D, Left("D") - Left("C"), 1);

        using WordDocument word = document.ToWord();
        W.TableRow[] rows = WordPartXml.Body(word).Descendants<W.TableRow>().ToArray();
        Assert.Equal(new[] { 1, 2 }, Spans(rows[0]));
        Assert.Equal(new[] { 2, 1 }, Spans(rows[1]));

        RtfDocument html = HtmlConversionDocument.Parse(document.ToHtml(RtfHtmlExportOptions.CreateRoundTripProfile())).ToRtf();
        Assert.Equal(new int?[] { 4000, 6000 }, Assert.Single(html.Blocks.OfType<RtfTable>()).Rows[1].Cells.Select(cell => cell.RightBoundaryTwips));

        static int[] Spans(W.TableRow row) => row.Elements<W.TableCell>().Select(cell => cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1).ToArray();
    }

    [Theory]
    [InlineData("", 30D)]
    [InlineData(@"\htmautsp", 20D)]
    public void SpaceBetweenParagraphsFollowsTheDocumentSetting(string setting, double expected) {
        double Gap(string control, string after, string before, int size = 24) {
            // Automatic spacing follows the line height, which needs a font that states one.
            RtfPdfExportOptions options = PortableOptions();
            options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Spacing Test",
                OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, Enumerable.Range(32, 95).ToArray())));
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(RtfDocument.Parse(
                @"{\rtf1\ansi\deff0{\fonttbl{\f0 Spacing Test;}}" + control + $@"\pard{after}\fs{size} A\par\pard{before}\fs24 B\par}}").ToPdf(options).ToBytes());
            double Baseline(string text) => Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == text).StartBaseLine.Y;
            return Baseline("A") - Baseline("B");
        }

        Assert.Equal(expected, Gap(setting, @"\sa400", @"\sb200") - Gap(setting, @"\sa0", @"\sb0"), 1);
        Assert.Equal(expected, Gap(setting, @"\sa400", @"\sect\sbknone\pard\sb200") - Gap(setting, @"\sa0", @"\sect\sbknone\pard\sb0"), 1);
        // Automatic spacing counts as well when only the larger distance stays.
        double automatic = Gap(setting, @"\saauto1", @"\sb0") - Gap(setting, @"\sa0", @"\sb0");
        Assert.InRange(automatic, 1D, 9D);
        Assert.Equal(setting.Length == 0 ? automatic + 10D : 10D, Gap(setting, @"\saauto1", @"\sb200") - Gap(setting, @"\sa0", @"\sb0"), 1);
        double large = Gap(setting, @"\saauto1", @"\sb0", 48) - Gap(setting, @"\sa0", @"\sb0", 48);
        Assert.Equal(2D * automatic, large, 1);
        Assert.Equal(setting.Length == 0 ? large + 10D : 10D, Gap(setting, @"\saauto1", @"\sb200", 48) - Gap(setting, @"\sa0", @"\sb0", 48), 1);
        using WordDocument word = WordDocument.Create();
        Assert.Contains(@"\htmautsp", word.ToRtf().ToRtf(), StringComparison.Ordinal);
    }

    [Fact]
    public void PlainTextBringsNoColourOrSpacingFromNewWordDocuments() {
        using WordDocument word = RtfDocument.Parse(
            @"{\rtf1\ansi\rtlgutter\linemod1\pgbrdrt\brdrs\brdrw10\pard Plain\par}").ToWord();

        W.DocDefaults defaults = WordPartXml.Styles(word).DocDefaults!;
        Assert.Empty(defaults.Descendants<W.Color>());
        Assert.Empty(defaults.Descendants<W.SpacingBetweenLines>());
        Assert.Empty(word.ValidateDocument());
    }

    [Fact]
    public void OrdinalWordsKeepTheTensOfTheirNumber() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\*\listtable{\list{\listlevel\levelnfc7\levelstartat21{\leveltext\'01\'00;}{\levelnumbers\'01;}}\listid1}}
{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}}\pard\ls1\ilvl0 Item\par}");

        Assert.Contains("Twenty-first", document.ToHtml(), StringComparison.Ordinal);
    }

    [Fact]
    public void AppendingADocumentLeavesTheMarkersOfTheSourceAlone() {
        RtfDocument source = RtfDocument.Parse(Lists);
        RtfDocument target = RtfDocument.Parse(@"{\rtf1\ansi{\fonttbl{\f0 Georgia;}{\f1 Verdana;}}{\colortbl;\red1\green2\blue3;}\pard Text\par}");
        string before = source.ToRtf();

        target.AppendDocument(source);

        Assert.Equal(before, source.ToRtf());
        Assert.Equal(192, target.GetColor(target.ListDefinitions[0].Levels[0].MarkerFormat.ForegroundColorIndex!.Value)!.Red);
    }

    [Fact]
    public void MergedCellsBesideWideCellsKeepTheirEdgesThroughHtml() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\trowd\cellx2000\clvmgf\cellx3000\intbl Wide\cell Tall\cell\row
\trowd\cellx1000\cellx2000\clvmrg\cellx3000\intbl A\cell B\cell\cell\row\pard\par}");

        RtfTable table = Assert.Single(HtmlConversionDocument.Parse(document.ToHtml(RtfHtmlExportOptions.CreateRoundTripProfile())).ToRtf().Blocks.OfType<RtfTable>());

        Assert.Equal(new int?[] { 2000, 3000 }, table.Rows[0].Cells.Select(cell => cell.RightBoundaryTwips));
        Assert.Equal(new int?[] { 1000, 2000, 3000 }, table.Rows[1].Cells.Select(cell => cell.RightBoundaryTwips));
        Assert.Equal(RtfTableCellMerge.Continue, table.Rows[1].Cells[2].VerticalMerge);
    }

    [Fact]
    public void StyleBordersThatStateOnlyAColourKeepTheLineOfTheirParent() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green0\blue0;\red0\green0\blue255;}{\stylesheet{\s1\brdrt\brdrs\brdrw20\brdrcf1 Base;}{\s2\sbasedon1 Child;}}\pard\s2 Text\par}");
        document.Styles.Single(style => style.Id == 2).TopBorder.ColorIndex = 2;
        var direct = new RtfParagraph { StyleId = 1 };
        direct.TopBorder.Color = OfficeColor.FromRgb(0, 128, 0);
        Assert.Equal(OfficeColor.FromRgb(0, 128, 0), document.ResolveParagraphFormatting(direct).TopBorder.Color);

        using WordDocument word = document.ToWord();

        W.TopBorder top = Assert.Single(WordPartXml.Styles(word).Descendants<W.Style>(), style => style.StyleName?.Val?.Value == "Child").Descendants<W.TopBorder>().Single();
        Assert.Equal((W.BorderValues.Single, 8U, "0000FF"), (top.Val!.Value, top.Size!.Value, top.Color!.Value));
    }

    [Theory]
    [InlineData(@"\sect\sbknone\sect\sbknone C", 1)]
    [InlineData(@"\page\par C", 2)]
    [InlineData(@"\par\pard\absw2000\posx6000 X\par\pard\brdrt\brdrs\brdrw10\brdrb\brdrs\brdrw10 C", 1)]
    [InlineData(@"\par\pard\absw2000\nowrap X\par\pard\brdrt\brdrs\brdrw10\brdrb\brdrs\brdrw10 C", 2)]
    [InlineData(@"\par\ls0{\pict\pngblip\picwgoal300\pichgoal300 PNG} C", 2)]
    [InlineData(@"\par{\pict\pngblip\picwgoal300\pichgoal300 PNG} C", 2)]
    public void OnlyNeighboursInTheTextShareAFrame(string between, int frames) {
        string picture = BitConverter.ToString(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=")).Replace("-", string.Empty);
        RtfDocument document = RtfDocument.Parse((@"{\rtf1\ansi\pard\brdrt\brdrs\brdrw10\brdrb\brdrs\brdrw10 A\par B" + between + @"\par}").Replace("PNG", picture));

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());

        Assert.Equal(2 * frames, pdf.GetPages().Sum(page => page.Paths.Count(path => path.IsStroked)));
    }

    [Theory]
    [InlineData(@"\trowd\trleft9360\cellx10080\intbl X\cell\row\pard\par")]
    [InlineData(@"\cols2\colno1\colw3000\colsr480\colno2\colw6400\pard X\par")]
    [InlineData(@"\cols2\colno1\colw3000\colsr480\colno2\colw5880\pard\li3600 X\par")]
    public void GeometryWiderThanThePageStillExportsToPdf(string body) {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\paperw12240\paperh15840\margl1440\margr1440" + body + "}");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());

        Assert.Contains(pdf.GetPage(1).Letters, letter => letter.Value == "X");
    }

    [Fact]
    public void PdfDrawsCharacterBordersOutlineAndShadow() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red0\green112\blue192;}\pard\fs24 Plain {\chbrdr\brdrs\brdrw20\brdrcf1 boxed}{\chbrdr\brdrs\brdrw20\brdrcf1\b  words} {\outl hollow} {\shad shaded}\par}");

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(PortableOptions());

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "RunFormattingFlattened");
        byte[] bytes = result.ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var boxed = pdf.GetPage(1).GetWords().First(word => word.Text == "boxed").BoundingBox;
        var words = pdf.GetPage(1).GetWords().First(word => word.Text.StartsWith("words", StringComparison.Ordinal)).BoundingBox;
        var lines = pdf.GetPage(1).Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()!.Value).ToArray();
        // Two runs with the same border share one frame: four lines around both.
        Assert.Equal(4, lines.Length);
        Assert.InRange(lines.Min(line => line.Left), boxed.Left - 3D, boxed.Left);
        Assert.InRange(lines.Max(line => line.Right), words.Right, words.Right + 3D);
        Assert.Contains("1 Tr", System.Text.Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
        // The shadow repeats the glyphs without repeating the text.
        Assert.Equal("Plain boxed words hollow shaded", PdfCore.PdfReadDocument.Open(bytes).ExtractText().Trim());
    }

    [Fact]
    public void RightToLeftSectionsFillTheirColumnsFromTheRight() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\paperw12240\margl1440\margr1440\sectd\cols2\colno1\colw5760\colsr360\colno2\colw3240\rtlsect\pard FIRST\par\column SECOND\par}");

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence();

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "SectionColumnsFlattened");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        double Left(string text) => pdf.GetPage(1).GetWords().Single(word => word.Text == text).BoundingBox.Left;
        double textLeft = 540D - 288D;
        Assert.Equal(textLeft, Left("FIRST"), 0);
        Assert.Equal(textLeft - 18D - 162D, Left("SECOND"), 0);
    }

    [Fact]
    public void PictureBulletsKeepTheirPicture() {
        const string png = "89504e470d0a1a0a0000000d494844520000001000000010080200000090916836000000164944415478da635058e040126218d530aa61f86a0000f9f90010b725bc980000000049454e44ae426082";
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi{\*\listtable{\*\listpicture{\*\shppict{\pict\pngblip\picw16\pich16\picwgoal240\pichgoal240 " + png + @"}}{\nonshppict{\pict\wmetafile8 00}}}
{\list{\listlevel\levelnfc23\levelstartat1\levelpicture0{\leveltext\'01\u8226 ?;}{\levelnumbers;}\fi-360\li720}\listid1}}
{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}}\pard\ls1\ilvl0\fi-360\li720\fs24 Item\par}");
        byte[] expected = Assert.Single(source.ListDefinitions).Levels[0].Picture!.Data;

        using WordDocument word = source.ToWord();
        Assert.Empty(word.ValidateDocument());
        foreach (RtfDocument returned in new[] {
            RtfDocument.Parse(source.ToRtf()),
            RtfDocument.Parse(word.ToRtf().ToRtf()),
            HtmlConversionDocument.Parse(source.ToHtml(RtfHtmlExportOptions.CreateRoundTripProfile())).ToRtf()
        }) {
            RtfImage picture = returned.ListDefinitions.SelectMany(definition => definition.Levels).Single(level => level.Picture != null).Picture!;
            Assert.Equal(expected, picture.Data);
            Assert.Equal(12D, picture.DesiredWidth!.Value.ToPoints(), 1);
        }

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(source.ToPdf(PortableOptions()).ToBytes());
        var page = pdf.GetPage(1);
        var bullet = Assert.Single(page.GetImages()).Bounds;
        Assert.Equal(10.8D, bullet.Height, 1);
        Assert.True(bullet.Right < Assert.Single(page.GetWords()).BoundingBox.Left);
    }

    [Fact]
    public void CroppedPictureBulletsKeepTheirCropAndUnusableOnesBecomeText() {
        const string png = "89504e470d0a1a0a0000000d494844520000001000000010080200000090916836000000164944415478da635058e040126218d530aa61f86a0000f9f90010b725bc980000000049454e44ae426082";
        RtfDocument Create(string crop) => RtfDocument.Parse(@"{\rtf1\ansi{\*\listtable{\*\listpicture{\*\shppict{\pict\pngblip\picwgoal240\pichgoal240" + crop + " " + png + @"}}}
{\list{\listlevel\levelnfc23\levelstartat1\levelpicture0{\leveltext\'01\u8226 ?;}{\levelnumbers;}\fi-360\li720}\listid1}}
{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}}\pard\ls1\ilvl0\fi-360\li720\fs24 Item\par}");

        RtfDocument cropped = Create(@"\piccropl120\piccropr-60");
        using WordDocument word = cropped.ToWord();
        foreach (RtfDocument returned in new[] {
            RtfDocument.Parse(word.ToRtf().ToRtf()),
            HtmlConversionDocument.Parse(cropped.ToHtml(RtfHtmlExportOptions.CreateRoundTripProfile())).ToRtf()
        }) {
            RtfImage picture = returned.ListDefinitions.SelectMany(definition => definition.Levels).Single(level => level.Picture != null).Picture!;
            Assert.Equal((12D, 6D, -3D), (Math.Round(picture.DesiredWidth!.Value.ToPoints(), 1), Math.Round(picture.CropLeft!.Value.ToPoints(), 1), Math.Round(picture.CropRight!.Value.ToPoints(), 1)));
        }

        byte[] hdr = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(16, 16, OfficeColor.Red), OfficeImageExportFormat.Avif);
        int nclx = 0;
        while (hdr[nclx] != 'n' || hdr[nclx + 1] != 'c' || hdr[nclx + 2] != 'l' || hdr[nclx + 3] != 'x') nclx++;
        hdr[nclx + 7] = 16;
        string relationship;
        using (var stream = new MemoryStream(hdr)) relationship = word.AddNumberingPicture(stream, OfficeImageFormat.Avif);
        string? original = null;
        WordPartXml.EditNumbering(word, numbering => {
            var data = numbering.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Single();
            original = data.RelationshipId;
            data.RelationshipId = relationship;
        });
        Assert.Contains(word.ConvertToRtfWithEvidence().Report.NativeDiagnostics, item =>
            item.Code == global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated && item.Feature == "list-picture" && item.Count == 1);
        WordPartXml.EditNumbering(word, numbering => numbering.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Single().RelationshipId = original);

        // A damaged crop that leaves next to nothing would ask for an endless picture.
        WordPartXml.EditNumbering(word, numbering => {
            var data = numbering.Descendants<DocumentFormat.OpenXml.Vml.ImageData>().Single();
            data.CropLeft = "0.9999999999999999";
            data.CropRight = null;
        });
        Assert.Contains(word.ConvertToRtfWithEvidence().Report.NativeDiagnostics, item => item.Code == "WordRtfPictureBulletsFlattened" && item.Count == 1);
        WordPartXml.EditNumbering(word, numbering => {
            W.Level level = numbering.Descendants<W.LevelPictureBulletId>().Single().Ancestors<W.Level>().Single();
            var copy = (W.Level)level.CloneNode(true);
            numbering.Elements<W.NumberingInstance>().First().AppendChild(new W.LevelOverride(copy) { LevelIndex = copy.LevelIndex!.Value });
            level.RemoveAllChildren<W.LevelPictureBulletId>();
        });
        Assert.Contains(word.ConvertToRtfWithEvidence().Report.NativeDiagnostics, item => item.Code == "WordRtfPictureBulletsFlattened" && item.Count == 1);

        RtfDocument unusable = Create(@"\piccropl240");
        RtfConversionResult<WordDocument> converted = unusable.ConvertToWordWithEvidence();
        using WordDocument fallback = converted.Value;
        Assert.Contains(converted.Report.NativeDiagnostics, item => item.Code == "RtfWordPictureBulletsFlattened");
        Assert.DoesNotContain("<img", unusable.ToHtml(), StringComparison.Ordinal);
        unusable.ListDefinitions[0].Levels[0].PictureIndex = null;
        PdfCore.PdfDocumentConversionResult pdf = unusable.ConvertToPdfWithEvidence();
        Assert.Contains(pdf.Warnings, warning => warning.Code == "ListPictureFlattened");
        Assert.Contains("Item", PdfCore.PdfReadDocument.Open(pdf.ToBytes()).Pages[0].ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OnlyDistinctPictureBulletsCountTowardsTheirTotalSize(bool distinct) {
        var noise = new byte[1024 * 1024 * 4];
        new Random(1).NextBytes(noise);
        RtfDocument source = RtfDocument.Create();
        for (int list = 1; list <= 3; list++) {
            RtfListDefinition definition = source.AddListDefinition(list);
            for (int level = 0; level < 9; level++) definition.AddLevel(RtfListKind.Bullet).Text = "\u2022";
        }
        source.ListDefinitions[0].Levels[0].Picture = new RtfImage(OfficeImageFormat.Png, OfficeIMO.Drawing.OfficePngWriter.EncodeRgba(1024, 1024, noise)) {
            DesiredWidth = OfficeLength.Points(12), DesiredHeight = OfficeLength.Points(12)
        };
        using WordDocument word = source.ToWord();
        WordPartXml.EditNumbering(word, numbering => {
            var bullet = numbering.Elements<W.NumberingPictureBullet>().Single();
            int id = 0;
            foreach (W.Level level in numbering.Descendants<W.Level>()) {
                if (id > 0) {
                    var copy = (W.NumberingPictureBullet)bullet.CloneNode(true);
                    copy.NumberingPictureBulletId = id;
                    copy.Descendants<DocumentFormat.OpenXml.Vml.Shape>().Single().Style = "width:" + (distinct ? 12 + id : 12) + "pt;height:12pt";
                    numbering.InsertAfter(copy, numbering.Elements<W.NumberingPictureBullet>().Last());
                }
                level.RemoveAllChildren<W.LevelPictureBulletId>();
                level.AddChild(new W.LevelPictureBulletId { Val = id++ }, true);
            }
        });

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        RtfImage[] pictures = result.Value.ListDefinitions.SelectMany(definition => definition.Levels).Select(level => level.Picture).OfType<RtfImage>().ToArray();
        if (!distinct) {
            Assert.Equal(27, pictures.Length);
            return;
        }
        Assert.InRange(pictures.Sum(picture => picture.Length), 32L * 1024 * 1024, 64L * 1024 * 1024);
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "WordRtfPictureBulletsFlattened" && item.Count == 27 - pictures.Length);
    }

    [Fact]
    public void AListPictureInANestedLayoutKeepsItsMarker() {
        string picture = BitConverter.ToString(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=")).Replace("-", string.Empty);
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;}{\*\listtable{\list{\listlevel\levelnfc0\levelstartat7{\leveltext\'02\'00.;}{\levelnumbers\'01;}\fi-360\li720}\listid1}}
{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}}\trowd\cellx3000\intbl\cbpat1\ls1\ilvl0{\pict\pngblip\picwgoal600\pichgoal600 " + picture + @"}\cell\row\pard\par}");

        Assert.Contains("7.", PdfCore.PdfReadDocument.Open(document.ToPdf().ToBytes()).Pages[0].ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void AnEmptyListItemAfterANestedTableIsCounted() {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\*\listtable{\list{\listlevel\levelnfc0\levelstartat7{\leveltext\'02\'00.;}{\levelnumbers\'01;}\fi-360\li720}\listid1}}
{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}}\trowd\cellx5000\pard\intbl\itap2 Inner\nestcell{\*\nesttableprops\trowd\cellx2000\nestrow}\pard\intbl\itap1\ls1\ilvl0\cell\row\pard\ls1\ilvl0 Next\par}");

        string text = PdfCore.PdfReadDocument.Open(document.ToPdf().ToBytes()).Pages[0].ExtractText();

        Assert.Contains("7.", text, StringComparison.Ordinal);
        Assert.Contains("8.", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ShadedCellParagraphsExportUnderAnyCallerTableStyle(bool shrink) {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;}\trowd\cellx3000\intbl\cbpat1 Shaded\cell\row\pard\par}");
        RtfPdfExportOptions options = PortableOptions();
        options.PdfOptions!.DefaultTableStyle = shrink ? new PdfCore.PdfTableStyle { ShrinkTextToFit = true }
            : new PdfCore.PdfTableStyle { FixedRowHeights = new List<OfficeLength?> { OfficeLength.Points(40) } };

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);

        Assert.Contains(result.Warnings, warning => warning.Code == "CellParagraphDecorationsOmitted");
        Assert.Contains("Shaded", PdfCore.PdfReadDocument.Open(result.ToBytes()).Pages[0].ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(100, null)]
    [InlineData(200, 6D)]
    [InlineData(200, 0.5D)]
    public void ShadedCellParagraphsExportInColumnsNarrowerThanTheCallersPadding(int width, double? callerWidth) {
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;}\trowd\cellx" + width + @"\cellx5000\intbl\cbpat1 X\cell\cbpat1 Shaded\cell\row\pard\par}");
        RtfPdfExportOptions options = PortableOptions();
        options.PdfOptions!.DefaultTableStyle = new PdfCore.PdfTableStyle {
            ColumnWidths = callerWidth is { } points ? new List<OfficeLength?> { OfficeLength.Points(points), OfficeLength.Points(200) } : null
        };

        Assert.Contains("Shaded", PdfCore.PdfReadDocument.Open(document.ToPdf(options).ToBytes()).Pages[0].ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void ShadingAddsNoSpaceBelowTheLastParagraphOfACell() {
        double NextRow(string shading) {
            RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;}\trowd\cellx3000\pard\intbl\saauto1" + shading + @" First\cell\row\trowd\cellx3000\pard\intbl Second\cell\row\pard\par}");
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());
            return pdf.GetPage(1).GetWords().Single(word => word.Text == "Second").BoundingBox.Bottom;
        }

        Assert.Equal(NextRow(string.Empty), NextRow(@"\cbpat1"), 1);
    }

    [Fact]
    public void AutomaticSpacingPartsParagraphsBesideShadedOnesInACell() {
        double Gap(string shading) {
            RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;}\trowd\cellx3000\pard\intbl\saauto1 First\par\pard\intbl" + shading + @" Second\cell\row\pard\par}");
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());
            var words = pdf.GetPage(1).GetWords().ToArray();
            return words.Single(word => word.Text == "First").Letters[0].StartBaseLine.Y - words.Single(word => word.Text == "Second").Letters[0].StartBaseLine.Y;
        }

        Assert.Equal(Gap(string.Empty), Gap(@"\cbpat1"), 1);
    }

    [Fact]
    public void ALargeBulletPictureIsNotRepeatedWithoutEndInHtml() {
        var noise = new byte[400 * 400 * 4];
        new Random(1).NextBytes(noise);
        RtfDocument document = RtfDocument.Create();
        RtfListLevel level = document.AddListDefinition(1).AddLevel(RtfListKind.Bullet);
        level.Text = "\u2022";
        level.Picture = new RtfImage(OfficeImageFormat.Png, OfficeIMO.Drawing.OfficePngWriter.EncodeRgba(400, 400, noise));
        document.AddListOverride(1, 1);
        for (int item = 0; item < 100; item++) document.AddParagraph("Item").ListId = 1;

        RtfToHtmlResult result = document.ConvertToHtmlWithEvidence(new RtfHtmlExportOptions { ImageExportMode = OfficeImageExportMode.Embedded });

        Assert.InRange(result.Value.Split(new[] { "<img" }, StringSplitOptions.None).Length - 1, 10, 50);
        Assert.Equal(100, result.Value.Split(new[] { "Item" }, StringSplitOptions.None).Length - 1);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "RtfHtmlListPictureFlattened");
        RtfListFormatting first = document.ResolveListFormatting(document.Paragraphs[0])!, second = document.ResolveListFormatting(document.Paragraphs[1])!;
        Assert.NotSame(first.Level.Picture, second.Level.Picture);
        Assert.Same(first.Level.Picture!.Data, second.Level.Picture!.Data);

        int resolved = 0;
        document.ToHtml(new RtfHtmlExportOptions { ImageSourceResolver = _ => "bullet" + ++resolved + ".png" });
        Assert.Equal(1, resolved);
    }

    [Fact]
    public void ShadingOfAPictureInACellIsDrawnBehindThePicture() {
        string picture = BitConverter.ToString(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=")).Replace("-", string.Empty);
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi{\colortbl;\red255\green242\blue204;}\trowd\cellx3000\intbl\cbpat1{\pict\pngblip\picwgoal600\pichgoal600 " + picture + @"}\cell\row\pard\par}");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PortableOptions()).ToBytes());

        var image = Assert.Single(pdf.GetPage(1).GetImages()).Bounds;
        Assert.Contains(pdf.GetPage(1).Paths, path => path.IsFilled && path.GetBoundingRectangle() is { } fill &&
            fill.Bottom <= image.Bottom + 0.1 && fill.Top >= image.Top - 0.1 && fill.Width > image.Width);
    }

    [Fact]
    public void ALineBetweenParagraphsSurvivesHtmlWithoutStyles() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("A").BetweenBorder.Style = RtfBorderStyle.Double;

        RtfDocument returned = HtmlConversionDocument.Parse(document.ToHtml(RtfHtmlExportOptions.CreateRoundTripProfile())).ToRtf();

        Assert.Equal(RtfBorderStyle.Double, Assert.Single(returned.Paragraphs).BetweenBorder.Style);
    }

    private static RtfPdfExportOptions PortableOptions() => new() {
        PdfOptions = new PdfCore.PdfCreateOptions {
            ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
            CompressContentStreams = false
        }
    };
}
