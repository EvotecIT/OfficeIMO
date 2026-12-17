using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public partial class WordRtfConverterTests {
    [Fact]
    public void Rtf_To_Word_Bridge_Applies_PageSetup_Headers_And_Footers() {
        RtfDocument rtfDocument = RtfDocument.Create();
        rtfDocument.PageSetup.PaperSize(OfficeLength.Points(841.9), OfficeLength.Points(595.3))
            .Margins(left: OfficeLength.Points(72), right: OfficeLength.Points(36), top: OfficeLength.Points(54), bottom: OfficeLength.Points(54))
            .Gutter(OfficeLength.Points(9), rtlGutter: true)
            .HeaderFooterDistance(headerDistance: OfficeLength.Points(18), footerDistance: OfficeLength.Points(27))
            .PageNumbering(start: 5, restart: true, format: RtfPageNumberFormat.LowerRoman)
            .Landscape()
            .DifferentFirstPageHeaderFooter();
        int red = rtfDocument.AddColor(255, 0, 0);
        int blue = rtfDocument.AddColor(0, 0, 255);
        rtfDocument.PageSetup.PageBorders.DisplayOptions(RtfPageBorderScope.AllExceptFirstPageInSection, displayBehindText: false, RtfPageBorderOffset.PageEdge);
        rtfDocument.PageSetup.PageBorders.Top.Style(RtfPageBorderStyle.Single).Width(OfficeLength.Points(1.5)).Space(OfficeLength.Points(24)).Color(rtfDocument.ResolveColor(red));
        rtfDocument.PageSetup.PageBorders.Bottom.Style(RtfPageBorderStyle.Double).Width(OfficeLength.Points(2.25)).Space(OfficeLength.Points(30)).Color(rtfDocument.ResolveColor(blue));
        rtfDocument.NoteSettings
            .FootnoteNumbering(start: 5, restart: RtfNoteNumberRestart.EachSection, format: RtfNoteNumberFormat.LowerRoman)
            .FootnotePlacement(RtfFootnotePlacement.BeneathText)
            .EndnoteNumbering(start: 7, restart: RtfNoteNumberRestart.Continuous, format: RtfNoteNumberFormat.Arabic)
            .EndnotePlacement(RtfEndnotePlacement.DocumentEnd);
        rtfDocument.Settings.DifferentOddAndEvenPages = true;
        rtfDocument.Settings.MirrorMargins = true;
        rtfDocument.AddHeader().AddParagraph("Header ").AddText("bold").Bold();
        rtfDocument.AddHeader(RtfHeaderFooterKind.FirstHeader).AddParagraph("First header");
        rtfDocument.AddHeader(RtfHeaderFooterKind.LeftHeader).AddParagraph("Even header");
        rtfDocument.AddFooter().AddParagraph("Footer text");
        rtfDocument.AddFooter(RtfHeaderFooterKind.LeftFooter).AddParagraph("Even footer");
        rtfDocument.AddParagraph("Body");

        using WordDocument word = rtfDocument.ToWord();

        Assert.Equal(OfficePageOrientation.Landscape, word.PageSetup.Orientation);
        Assert.Equal(16838U, checked((uint?)(word.PageSetup.Size.Width?.ToTwips())));
        Assert.Equal(11906U, checked((uint?)(word.PageSetup.Size.Height?.ToTwips())));
        Assert.Equal(1440U, checked((uint)(word.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
        Assert.Equal(720U, checked((uint)(word.PageSetup.Margins.Right.GetValueOrDefault().ToTwips())));
        Assert.Equal(1080, checked((int?)(word.PageSetup.Margins.Top?.ToTwips())));
        Assert.Equal(1080, checked((int?)(word.PageSetup.Margins.Bottom?.ToTwips())));
        Assert.Equal(180U, checked((uint)(word.PageSetup.Margins.Gutter.GetValueOrDefault().ToTwips())));
        Assert.Equal(360U, checked((uint)(word.PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips())));
        Assert.Equal(540U, checked((uint)(word.PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())));
        Assert.True(word.RtlGutter);
        WordSection firstSection = word.Sections[0];
        Assert.Equal(5, WordPartXml.SectionProperties(firstSection).GetFirstChild<PageNumberType>()!.Start?.Value);
        Assert.Equal(NumberFormatValues.LowerRoman, WordPartXml.SectionProperties(firstSection).GetFirstChild<PageNumberType>()!.Format?.Value);
        Assert.Equal(WordBorderStyle.Single, word.Borders.TopStyle);
        Assert.Equal(OfficeLength.Points(1.5), word.Borders.TopSize);
        Assert.Equal(OfficeLength.Points(24), word.Borders.TopSpace);
        Assert.Equal(OfficeColor.Parse("FF0000"), word.Borders.TopColor);
        Assert.Equal(WordBorderStyle.Double, word.Borders.BottomStyle);
        Assert.Equal(OfficeLength.Points(2.25), word.Borders.BottomSize);
        Assert.Equal(OfficeLength.Points(30), word.Borders.BottomSpace);
        Assert.Equal(OfficeColor.Parse("0000FF"), word.Borders.BottomColor);
        PageBorders appliedPageBorders = WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<PageBorders>()!;
        Assert.Equal(PageBorderDisplayValues.NotFirstPage, appliedPageBorders.Display?.Value);
        Assert.Equal(PageBorderZOrderValues.Front, appliedPageBorders.ZOrder?.Value);
        Assert.Equal(PageBorderOffsetValues.Page, appliedPageBorders.OffsetFrom?.Value);
        Assert.Equal(5, (int?)WordPartXml.SectionProperties(firstSection).GetFirstChild<FootnoteProperties>()!.NumberingStart?.Val?.Value);
        Assert.Equal(RestartNumberValues.EachSection, WordPartXml.SectionProperties(firstSection).GetFirstChild<FootnoteProperties>()!.NumberingRestart?.Val?.Value);
        Assert.Equal(NumberFormatValues.LowerRoman, WordPartXml.SectionProperties(firstSection).GetFirstChild<FootnoteProperties>()!.NumberingFormat?.Val?.Value);
        Assert.Equal(FootnotePositionValues.BeneathText, WordPartXml.SectionProperties(firstSection).GetFirstChild<FootnoteProperties>()!.FootnotePosition?.Val?.Value);
        Assert.Equal(7, (int?)WordPartXml.SectionProperties(firstSection).GetFirstChild<EndnoteProperties>()!.NumberingStart?.Val?.Value);
        Assert.Equal(RestartNumberValues.Continuous, WordPartXml.SectionProperties(firstSection).GetFirstChild<EndnoteProperties>()!.NumberingRestart?.Val?.Value);
        Assert.Equal(NumberFormatValues.Decimal, WordPartXml.SectionProperties(firstSection).GetFirstChild<EndnoteProperties>()!.NumberingFormat?.Val?.Value);
        Assert.Equal(EndnotePositionValues.DocumentEnd, WordPartXml.SectionProperties(firstSection).GetFirstChild<EndnoteProperties>()!.EndnotePosition?.Val?.Value);
        Assert.True(word.PageSetup.DifferentFirstPage);
        Assert.True(word.PageSetup.DifferentOddAndEvenPages);
        Assert.True(word.Settings.MirrorMargins);
        Assert.NotNull(word.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
        Assert.NotNull(word.PageSetup.GetHeader(OfficeHeaderFooterKind.First));
        Assert.NotNull(word.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));
        Assert.NotNull(word.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
        Assert.NotNull(word.PageSetup.GetFooter(OfficeHeaderFooterKind.Even));
        Assert.Equal("Header bold", string.Concat(word.PageSetup.Header.Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Equal("First header", string.Concat(word.PageSetup.FirstPageHeader.Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Equal("Even header", string.Concat(word.PageSetup.EvenPageHeader.Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Contains(word.PageSetup.Header.Paragraphs, paragraph => paragraph.Text == "bold" && paragraph.Bold);
        Assert.Equal("Footer text", string.Concat(word.PageSetup.Footer.Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Equal("Even footer", string.Concat(word.PageSetup.EvenPageFooter.Paragraphs.Select(paragraph => paragraph.Text)));
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Preserves_Sections_Columns_And_Section_PageSetup() {
        using WordDocument word = WordDocument.Create();
        word.Sections[0].AddParagraph("First section");
        WordSection second = word.AddSection(WordSectionBreakType.Continuous);
        second.AddParagraph("Second section");
        WordTable secondTable = second.AddTable(1, 2);
        secondTable.Rows[0].Cells[0].AddParagraph("S2A", removeExistingParagraphs: true);
        secondTable.Rows[0].Cells[1].AddParagraph("S2B", removeExistingParagraphs: true);

        WordSection first = word.Sections[0];
        first.PageSetup.Orientation = OfficePageOrientation.Landscape;
        first.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(841.9D);
        first.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(595.3D);
        first.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(72D);
        first.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(36D);
        first.PageSetup.Margins.Gutter = global::OfficeIMO.OfficeLength.Points(12D);
        first.PageSetup.Margins.HeaderDistance = global::OfficeIMO.OfficeLength.Points(15D);
        first.PageSetup.Margins.FooterDistance = global::OfficeIMO.OfficeLength.Points(21D);
        first.RtlGutter = true;
        first.AddPageNumbering(3, WordNumberFormat.UpperRoman);
        first.Borders.LeftStyle = WordBorderStyle.Dotted;
        first.Borders.LeftSize = OfficeLength.Points(1);
        first.Borders.LeftSpace = OfficeLength.Points(12);
        first.Borders.RightStyle = WordBorderStyle.Dashed;
        first.Borders.RightSize = OfficeLength.Points(1.25);
        first.Borders.RightSpace = OfficeLength.Points(14);
        WordPartXml.EditSectionProperties(first, properties => {
            PageBorders sectionPageBorders = properties.GetFirstChild<PageBorders>()!;
            sectionPageBorders.Display = PageBorderDisplayValues.FirstPage;
            sectionPageBorders.ZOrder = PageBorderZOrderValues.Back;
            sectionPageBorders.OffsetFrom = PageBorderOffsetValues.Page;
        });
        first.AddFootnoteProperties(WordNumberFormat.UpperLetter, WordFootnotePosition.PageBottom, WordNoteNumberRestart.EachPage, startNumber: 3);
        first.AddEndnoteProperties(WordNumberFormat.LowerLetter, WordEndnotePosition.SectionEnd, WordNoteNumberRestart.EachSection, startNumber: 9);
        first.PageSetup.DifferentFirstPage = true;
        WordPartXml.EditSectionProperties(first, xml => xml.Append(new VerticalTextAlignmentOnPage { Val = VerticalJustificationValues.Center }));
        first.ColumnCount = 2;
        first.ColumnsSpace = global::OfficeIMO.OfficeLength.Points(36);
        first.HasColumnSeparator = true;
        WordPartXml.EditSectionProperties(first, properties => {
            Columns firstColumns = properties.GetFirstChild<Columns>()!;
            firstColumns.EqualWidth = false;
            firstColumns.RemoveAllChildren<Column>();
            firstColumns.Append(new Column { Width = "3000", Space = "360" });
            firstColumns.Append(new Column { Width = "4000", Space = "0" });
        });
        WordPartXml.EditSectionProperties(first, xml => xml.Append(new LineNumberType {
            CountBy = 2,
            Distance = "360",
            Start = 10,
            Restart = LineNumberRestartValues.NewPage
        }));
        second.ColumnCount = 1;

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });

        Assert.Equal(2, rtfDocument.Sections.Count);
        Assert.Equal(RtfSectionBreakKind.Continuous, rtfDocument.Sections[1].BreakKind);
        Assert.Equal(2, rtfDocument.Sections[0].ColumnCount);
        Assert.Equal(720, rtfDocument.Sections[0].ColumnSpaceTwips);
        Assert.True(rtfDocument.Sections[0].ColumnSeparator);
        Assert.Collection(rtfDocument.Sections[0].Columns,
            column => {
                Assert.Equal(3000, column.WidthTwips);
                Assert.Equal(360, column.SpaceAfterTwips);
            },
            column => {
                Assert.Equal(4000, column.WidthTwips);
                Assert.Equal(0, column.SpaceAfterTwips);
            });
        Assert.Equal(16838, rtfDocument.Sections[0].PageSetup.PaperWidthTwips);
        Assert.True(rtfDocument.Sections[0].PageSetup.Landscape);
        Assert.Equal(240, rtfDocument.Sections[0].PageSetup.GutterWidthTwips);
        Assert.Equal(300, rtfDocument.Sections[0].PageSetup.HeaderDistanceTwips);
        Assert.Equal(420, rtfDocument.Sections[0].PageSetup.FooterDistanceTwips);
        Assert.True(rtfDocument.Sections[0].PageSetup.RtlGutter);
        Assert.Equal(3, rtfDocument.Sections[0].PageSetup.PageNumberStart);
        Assert.True(rtfDocument.Sections[0].PageSetup.PageNumberRestart);
        Assert.Equal(RtfPageNumberFormat.UpperRoman, rtfDocument.Sections[0].PageSetup.PageNumberFormat);
        Assert.Equal(RtfPageBorderScope.FirstPageInSection, rtfDocument.Sections[0].PageSetup.PageBorders.Scope);
        Assert.True(rtfDocument.Sections[0].PageSetup.PageBorders.DisplayBehindText);
        Assert.Equal(RtfPageBorderOffset.PageEdge, rtfDocument.Sections[0].PageSetup.PageBorders.OffsetFrom);
        Assert.Equal(RtfPageBorderStyle.Dotted, rtfDocument.Sections[0].PageSetup.PageBorders.Left.Style);
        Assert.Equal(OfficeLength.Points(1), rtfDocument.Sections[0].PageSetup.PageBorders.Left.Width);
        Assert.Equal(OfficeLength.Points(12), rtfDocument.Sections[0].PageSetup.PageBorders.Left.Space);
        Assert.Equal(RtfPageBorderStyle.Dashed, rtfDocument.Sections[0].PageSetup.PageBorders.Right.Style);
        Assert.Equal(OfficeLength.Points(1.25), rtfDocument.Sections[0].PageSetup.PageBorders.Right.Width);
        Assert.Equal(OfficeLength.Points(14), rtfDocument.Sections[0].PageSetup.PageBorders.Right.Space);
        Assert.Equal(3, rtfDocument.Sections[0].NoteSettings.FootnoteStartNumber);
        Assert.Equal(RtfNoteNumberRestart.EachPage, rtfDocument.Sections[0].NoteSettings.FootnoteRestart);
        Assert.Equal(RtfNoteNumberFormat.UpperLetter, rtfDocument.Sections[0].NoteSettings.FootnoteNumberFormat);
        Assert.Equal(RtfFootnotePlacement.PageBottom, rtfDocument.Sections[0].NoteSettings.FootnotePlacement);
        Assert.Equal(9, rtfDocument.Sections[0].NoteSettings.EndnoteStartNumber);
        Assert.Equal(RtfNoteNumberRestart.EachSection, rtfDocument.Sections[0].NoteSettings.EndnoteRestart);
        Assert.Equal(RtfNoteNumberFormat.LowerLetter, rtfDocument.Sections[0].NoteSettings.EndnoteNumberFormat);
        Assert.Equal(RtfEndnotePlacement.SectionEnd, rtfDocument.Sections[0].NoteSettings.EndnotePlacement);
        Assert.Equal(2, rtfDocument.Sections[0].LineNumbering.CountBy);
        Assert.Equal(360, rtfDocument.Sections[0].LineNumbering.DistanceFromTextTwips);
        Assert.Equal(10, rtfDocument.Sections[0].LineNumbering.StartNumber);
        Assert.Equal(RtfLineNumberRestart.EachPage, rtfDocument.Sections[0].LineNumbering.Restart);
        Assert.Equal(OfficeSectionVerticalAlignment.Center, rtfDocument.Sections[0].VerticalAlignment);
        Assert.True(rtfDocument.Sections[0].PageSetup.DifferentFirstPageHeaderFooter);
        RtfTable sectionTable = Assert.IsType<RtfTable>(rtfDocument.Sections[1].Blocks[1]);
        Assert.Equal("S2A", sectionTable.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
        Assert.Equal("S2B", sectionTable.Rows[0].Cells[1].Paragraphs[0].ToPlainText());
        Assert.Contains(@"\sectd", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\cols2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\colno1\colw3000\colsr360\colno2\colw4000\colsr0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\titlepg", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\guttersxn240", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\headery300", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\footery420", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\rtlgutter", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pgnstarts3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pgnucrm", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pgbrdropt41", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pgbrdrl\brdrdot\brdrw20\brsp12", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pgbrdrr\brdrdash\brdrw25\brsp14", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ftnstart3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ftnrstpg", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ftnnauc", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ftnbj", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\aftnstart9", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\aftnrestart", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\aftnnalc", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\aendnotes", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\linemod2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\linex360", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\linestarts10", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\lineppage", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\vertalc", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\linebetcol", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sbknone", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Exports_Single_Section_When_Only_Vertical_Alignment_Is_Set() {
        using WordDocument word = WordDocument.Create();
        WordPartXml.EditSectionProperties(word.Sections[0], xml => xml.Append(new VerticalTextAlignmentOnPage { Val = VerticalJustificationValues.Bottom }));
        word.Sections[0].AddParagraph("Single section");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });

        RtfSection section = Assert.Single(rtfDocument.Sections);
        Assert.Equal(OfficeSectionVerticalAlignment.Bottom, section.VerticalAlignment);
        Assert.Contains(@"\sectd", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\vertalb", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Preserves_Sections_Columns_And_Section_PageSetup() {
        RtfDocument rtfDocument = RtfDocument.Create();
        RtfSection first = rtfDocument.AddSection();
        first.PageSetup.PaperSize(OfficeLength.Points(841.9), OfficeLength.Points(595.3))
            .Margins(left: OfficeLength.Points(72), right: OfficeLength.Points(36), top: OfficeLength.Points(54), bottom: OfficeLength.Points(54))
            .Gutter(OfficeLength.Points(12), rtlGutter: true)
            .HeaderFooterDistance(headerDistance: OfficeLength.Points(15), footerDistance: OfficeLength.Points(21))
            .PageNumbering(start: 3, restart: true, format: RtfPageNumberFormat.UpperRoman)
            .Landscape()
            .DifferentFirstPageHeaderFooter();
        first.PageSetup.PageBorders.DisplayOptions(RtfPageBorderScope.FirstPageInSection, displayBehindText: true, RtfPageBorderOffset.PageEdge);
        first.PageSetup.PageBorders.Left.Style(RtfPageBorderStyle.Dotted).Width(OfficeLength.Points(1)).Space(OfficeLength.Points(12));
        first.PageSetup.PageBorders.Right.Style(RtfPageBorderStyle.Dashed).Width(OfficeLength.Points(1.25)).Space(OfficeLength.Points(14));
        first.NoteSettings
            .FootnoteNumbering(start: 3, restart: RtfNoteNumberRestart.EachPage, format: RtfNoteNumberFormat.UpperLetter)
            .FootnotePlacement(RtfFootnotePlacement.PageBottom)
            .EndnoteNumbering(start: 9, restart: RtfNoteNumberRestart.EachSection, format: RtfNoteNumberFormat.LowerLetter)
            .EndnotePlacement(RtfEndnotePlacement.SectionEnd);
        first.LineNumbering.CountBy(2).DistanceFromText(OfficeLength.Points(18)).StartNumber(10).Restart(RtfLineNumberRestart.EachPage);
        first.VerticalAlignment = OfficeSectionVerticalAlignment.Justified;
        first.ColumnCount = 2;
        first.ColumnSpaceTwips = 720;
        first.ColumnSeparator = true;
        first.AddColumn(width: OfficeLength.Points(150), spaceAfter: OfficeLength.Points(18));
        first.AddColumn(width: OfficeLength.Points(200), spaceAfter: OfficeLength.Points(0));
        first.AddParagraph("First section");
        RtfSection second = rtfDocument.AddSection(RtfSectionBreakKind.Continuous);
        second.ColumnCount = 1;
        second.AddParagraph("Second section");
        RtfTable sectionTable = second.AddTable(0, 1);
        RtfTableRow sectionRow = sectionTable.AddRow();
        sectionRow.AddCell(OfficeLength.Points(120)).AddParagraph("S2A");
        sectionRow.AddCell(OfficeLength.Points(240)).AddParagraph("S2B");

        using WordDocument word = rtfDocument.ToWord();

        Assert.Equal(2, word.Sections.Count);
        Assert.True(word.Sections[0].PageSetup.Orientation == OfficePageOrientation.Landscape);
        Assert.Equal(16838U, checked((uint?)(word.Sections[0].PageSetup.Size.Width?.ToTwips())));
        Assert.Equal(1440U, checked((uint)(word.Sections[0].PageSetup.Margins.Left.GetValueOrDefault().ToTwips())));
        Assert.Equal(240U, checked((uint)(word.Sections[0].PageSetup.Margins.Gutter.GetValueOrDefault().ToTwips())));
        Assert.Equal(300U, checked((uint)(word.Sections[0].PageSetup.Margins.HeaderDistance.GetValueOrDefault().ToTwips())));
        Assert.Equal(420U, checked((uint)(word.Sections[0].PageSetup.Margins.FooterDistance.GetValueOrDefault().ToTwips())));
        Assert.True(word.Sections[0].RtlGutter);
        Assert.Equal(3, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<PageNumberType>()!.Start?.Value);
        Assert.Equal(NumberFormatValues.UpperRoman, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<PageNumberType>()!.Format?.Value);
        Assert.Equal(WordBorderStyle.Dotted, word.Sections[0].Borders.LeftStyle);
        Assert.Equal(OfficeLength.Points(1), word.Sections[0].Borders.LeftSize);
        Assert.Equal(OfficeLength.Points(12), word.Sections[0].Borders.LeftSpace);
        Assert.Equal(WordBorderStyle.Dashed, word.Sections[0].Borders.RightStyle);
        Assert.Equal(OfficeLength.Points(1.25), word.Sections[0].Borders.RightSize);
        Assert.Equal(OfficeLength.Points(14), word.Sections[0].Borders.RightSpace);
        PageBorders wordSectionPageBorders = WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<PageBorders>()!;
        Assert.Equal(PageBorderDisplayValues.FirstPage, wordSectionPageBorders.Display?.Value);
        Assert.Equal(PageBorderZOrderValues.Back, wordSectionPageBorders.ZOrder?.Value);
        Assert.Equal(PageBorderOffsetValues.Page, wordSectionPageBorders.OffsetFrom?.Value);
        Assert.Equal(3, (int?)WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<FootnoteProperties>()!.NumberingStart?.Val?.Value);
        Assert.Equal(RestartNumberValues.EachPage, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<FootnoteProperties>()!.NumberingRestart?.Val?.Value);
        Assert.Equal(NumberFormatValues.UpperLetter, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<FootnoteProperties>()!.NumberingFormat?.Val?.Value);
        Assert.Equal(FootnotePositionValues.PageBottom, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<FootnoteProperties>()!.FootnotePosition?.Val?.Value);
        Assert.Equal(9, (int?)WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<EndnoteProperties>()!.NumberingStart?.Val?.Value);
        Assert.Equal(RestartNumberValues.EachSection, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<EndnoteProperties>()!.NumberingRestart?.Val?.Value);
        Assert.Equal(NumberFormatValues.LowerLetter, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<EndnoteProperties>()!.NumberingFormat?.Val?.Value);
        Assert.Equal(EndnotePositionValues.SectionEnd, WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<EndnoteProperties>()!.EndnotePosition?.Val?.Value);
        LineNumberType wordLineNumbering = WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<LineNumberType>()!;
        Assert.NotNull(wordLineNumbering);
        Assert.Equal(2, (int?)wordLineNumbering.CountBy?.Value);
        Assert.Equal("360", wordLineNumbering.Distance?.Value);
        Assert.Equal(10, (int?)wordLineNumbering.Start?.Value);
        Assert.Equal(LineNumberRestartValues.NewPage, wordLineNumbering.Restart?.Value);
        VerticalTextAlignmentOnPage wordVerticalAlignment = WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<VerticalTextAlignmentOnPage>()!;
        Assert.NotNull(wordVerticalAlignment);
        Assert.Equal(VerticalJustificationValues.Both, wordVerticalAlignment.Val?.Value);
        Assert.True(word.Sections[0].PageSetup.DifferentFirstPage);
        Assert.Equal(2, word.Sections[0].ColumnCount);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(36), word.Sections[0].ColumnsSpace);
        Assert.True(word.Sections[0].HasColumnSeparator);
        Columns wordColumns = WordPartXml.SectionProperties(word.Sections[0]).GetFirstChild<Columns>()!;
        Assert.False(wordColumns.EqualWidth?.Value ?? true);
        Assert.Collection(wordColumns.Elements<Column>(),
            column => {
                Assert.Equal("3000", column.Width?.Value);
                Assert.Equal("360", column.Space?.Value);
            },
            column => {
                Assert.Equal("4000", column.Width?.Value);
                Assert.Equal("0", column.Space?.Value);
            });
        Assert.Equal(1, word.Sections[1].ColumnCount);
        Assert.Equal("First section", string.Concat(word.Sections[0].Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Equal("Second section", string.Concat(word.Sections[1].Paragraphs.Select(paragraph => paragraph.Text)));
        WordTable wordSectionTable = Assert.Single(word.Sections[1].Tables);
        Assert.Equal("S2A", GetCellText(wordSectionTable, 0, 0));
        Assert.Equal("S2B", GetCellText(wordSectionTable, 0, 1));
    }
}
