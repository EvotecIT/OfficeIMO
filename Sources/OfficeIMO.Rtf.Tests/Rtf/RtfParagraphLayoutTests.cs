using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfParagraphLayoutTests {
    [Fact]
    public void Read_Binds_Paragraph_Layout_Controls_Without_Leaking() {
        const string rtf = @"{\rtf1\ansi\pard\pagebb\keepn\keep\noline\hyphpar0\contextualspace\adjustright\nosnaplinegrid\nowidctlpar\outlinelevel2\sb120\sa240\sbauto1\saauto0\sl360\slmult0 Layout\par\pard Plain\par}";

        RtfReadResult result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtfLossless());
        Assert.Equal(2, result.Document.Paragraphs.Count);
        RtfParagraph layout = result.Document.Paragraphs[0];
        Assert.Equal("Layout", layout.ToPlainText());
        Assert.True(layout.PageBreakBefore);
        Assert.True(layout.KeepWithNext);
        Assert.True(layout.KeepLinesTogether);
        Assert.True(layout.SuppressLineNumbers);
        Assert.False(layout.AutoHyphenation);
        Assert.True(layout.ContextualSpacing);
        Assert.True(layout.AdjustRightIndent);
        Assert.False(layout.SnapToLineGrid);
        Assert.False(layout.WidowControl);
        Assert.Equal(2, layout.OutlineLevel);
        Assert.Equal(120, layout.SpaceBeforeTwips);
        Assert.Equal(240, layout.SpaceAfterTwips);
        Assert.True(layout.SpaceBeforeAuto);
        Assert.False(layout.SpaceAfterAuto);
        Assert.Equal(360, layout.LineSpacingTwips);
        Assert.False(layout.LineSpacingMultiple);

        RtfParagraph plain = result.Document.Paragraphs[1];
        Assert.Equal("Plain", plain.ToPlainText());
        Assert.False(plain.PageBreakBefore);
        Assert.False(plain.KeepWithNext);
        Assert.False(plain.KeepLinesTogether);
        Assert.False(plain.SuppressLineNumbers);
        Assert.Null(plain.AutoHyphenation);
        Assert.Null(plain.ContextualSpacing);
        Assert.Null(plain.AdjustRightIndent);
        Assert.Null(plain.SnapToLineGrid);
        Assert.Null(plain.WidowControl);
        Assert.Null(plain.OutlineLevel);
        Assert.Null(plain.SpaceBeforeTwips);
        Assert.Null(plain.SpaceAfterTwips);
        Assert.Null(plain.SpaceBeforeAuto);
        Assert.Null(plain.SpaceAfterAuto);
        Assert.Null(plain.LineSpacingTwips);
        Assert.Null(plain.LineSpacingMultiple);
    }

    [Fact]
    public void Write_And_Read_Paragraph_Layout_Controls_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Layout")
            .Pagination(pageBreakBefore: true, keepWithNext: true, keepLinesTogether: true, widowControl: false, suppressLineNumbers: true, autoHyphenation: false)
            .ContextualSpacing()
            .AdjustRightIndent()
            .SnapToLineGrid(false)
            .OutlineLevel(2)
            .ParagraphSpacing(before: OfficeLength.Points(6), after: OfficeLength.Points(12), beforeAuto: true, afterAuto: false)
            .LineSpacing(RtfLineSpacing.AtLeast(OfficeLength.Points(18)));
        document.AddParagraph("Hyphenate")
            .Pagination(autoHyphenation: true);
        document.AddParagraph("No contextual")
            .ContextualSpacing(false);
        document.AddParagraph("No adjust")
            .AdjustRightIndent(false);
        document.AddParagraph("Snap")
            .SnapToLineGrid();
        document.AddParagraph("Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        RtfReadResult read = RtfDocument.Parse(rtf);

        Assert.Contains(@"\pagebb", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\keepn", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\keep", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\noline", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\hyphpar0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\contextualspace\adjustright\nosnaplinegrid\nowidctlpar", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\hyphpar\ql Hyphenate", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\contextualspace0\ql No contextual", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\adjustright0\ql No adjust", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nosnaplinegrid0\ql Snap", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nowidctlpar", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\outlinelevel2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sb120", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sa240", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sbauto1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\saauto0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sl360", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\slmult0", rtf, StringComparison.Ordinal);

        RtfParagraph layout = read.Document.Paragraphs[0];
        Assert.True(layout.PageBreakBefore);
        Assert.True(layout.KeepWithNext);
        Assert.True(layout.KeepLinesTogether);
        Assert.True(layout.SuppressLineNumbers);
        Assert.False(layout.AutoHyphenation);
        Assert.True(layout.ContextualSpacing);
        Assert.True(layout.AdjustRightIndent);
        Assert.False(layout.SnapToLineGrid);
        Assert.False(layout.WidowControl);
        Assert.Equal(2, layout.OutlineLevel);
        Assert.Equal(120, layout.SpaceBeforeTwips);
        Assert.Equal(240, layout.SpaceAfterTwips);
        Assert.True(layout.SpaceBeforeAuto);
        Assert.False(layout.SpaceAfterAuto);
        Assert.Equal(360, layout.LineSpacingTwips);
        Assert.False(layout.LineSpacingMultiple);

        RtfParagraph hyphenate = read.Document.Paragraphs[1];
        Assert.True(hyphenate.AutoHyphenation);
        Assert.Null(hyphenate.ContextualSpacing);
        Assert.Null(hyphenate.AdjustRightIndent);
        Assert.Null(hyphenate.SnapToLineGrid);

        RtfParagraph noContextual = read.Document.Paragraphs[2];
        Assert.False(noContextual.ContextualSpacing);

        RtfParagraph noAdjust = read.Document.Paragraphs[3];
        Assert.False(noAdjust.AdjustRightIndent);

        RtfParagraph snap = read.Document.Paragraphs[4];
        Assert.True(snap.SnapToLineGrid);

        RtfParagraph plain = read.Document.Paragraphs[5];
        Assert.False(plain.PageBreakBefore);
        Assert.False(plain.KeepWithNext);
        Assert.False(plain.KeepLinesTogether);
        Assert.False(plain.SuppressLineNumbers);
        Assert.Null(plain.AutoHyphenation);
        Assert.Null(plain.ContextualSpacing);
        Assert.Null(plain.AdjustRightIndent);
        Assert.Null(plain.SnapToLineGrid);
        Assert.Null(plain.WidowControl);
        Assert.Null(plain.OutlineLevel);
        Assert.Null(plain.SpaceBeforeTwips);
        Assert.Null(plain.SpaceAfterTwips);
        Assert.Null(plain.SpaceBeforeAuto);
        Assert.Null(plain.SpaceAfterAuto);
        Assert.Null(plain.LineSpacingTwips);
        Assert.Null(plain.LineSpacingMultiple);
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Carries_Paragraph_Layout_Controls() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Layout");
        paragraph.PageBreakBefore = true;
        paragraph.KeepWithNext = true;
        paragraph.KeepLinesTogether = true;
        paragraph.LineSpacingBefore = global::OfficeIMO.OfficeLength.Points(6D);
        paragraph.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);
        paragraph.LineSpacing = global::OfficeIMO.Word.WordLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(360) * 635)));
        paragraph.Edit(xml => xml.ParagraphProperties ??= new ParagraphProperties());
        paragraph.Edit(xml => xml.ParagraphProperties.SpacingBetweenLines ??= new SpacingBetweenLines());
        paragraph.Edit(xml => xml.ParagraphProperties.SpacingBetweenLines.BeforeAutoSpacing = true);
        paragraph.Edit(xml => xml.ParagraphProperties.SpacingBetweenLines.AfterAutoSpacing = false);
        paragraph.Edit(xml => xml.ParagraphProperties.SuppressLineNumbers = new SuppressLineNumbers());
        paragraph.Edit(xml => xml.ParagraphProperties.SuppressAutoHyphens = new SuppressAutoHyphens());
        paragraph.Edit(xml => xml.ParagraphProperties.ContextualSpacing = new ContextualSpacing());
        paragraph.Edit(xml => xml.ParagraphProperties.AdjustRightIndent = new AdjustRightIndent());
        paragraph.Edit(xml => xml.ParagraphProperties.SnapToGrid = new SnapToGrid { Val = false });
        paragraph.Edit(xml => xml.ParagraphProperties.WidowControl = new WidowControl { Val = false });
        paragraph.Edit(xml => xml.ParagraphProperties.OutlineLevel = new OutlineLevel { Val = 2 });

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.True(rtfParagraph.PageBreakBefore);
        Assert.True(rtfParagraph.KeepWithNext);
        Assert.True(rtfParagraph.KeepLinesTogether);
        Assert.True(rtfParagraph.SuppressLineNumbers);
        Assert.False(rtfParagraph.AutoHyphenation);
        Assert.True(rtfParagraph.ContextualSpacing);
        Assert.True(rtfParagraph.AdjustRightIndent);
        Assert.False(rtfParagraph.SnapToLineGrid);
        Assert.False(rtfParagraph.WidowControl);
        Assert.Equal(2, rtfParagraph.OutlineLevel);
        Assert.Equal(120, rtfParagraph.SpaceBeforeTwips);
        Assert.Equal(240, rtfParagraph.SpaceAfterTwips);
        Assert.True(rtfParagraph.SpaceBeforeAuto);
        Assert.False(rtfParagraph.SpaceAfterAuto);
        Assert.Equal(-360, rtfParagraph.LineSpacingTwips);
        Assert.False(rtfParagraph.LineSpacingMultiple);
        Assert.Contains(@"\pagebb", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\keepn", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\keep", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\noline", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\hyphpar0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\contextualspace", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\adjustright", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nosnaplinegrid", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nowidctlpar", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\outlinelevel2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sb120", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sa240", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sbauto1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\saauto0", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sl-360", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\slmult0", rtf, StringComparison.Ordinal);

        WordParagraph roundTripParagraph = Assert.Single(roundTrip.Paragraphs);
        Assert.True(roundTripParagraph.PageBreakBefore);
        Assert.True(roundTripParagraph.KeepWithNext);
        Assert.True(roundTripParagraph.KeepLinesTogether);
        Assert.NotNull(roundTripParagraph.Xml().ParagraphProperties?.SuppressLineNumbers);
        Assert.NotNull(roundTripParagraph.Xml().ParagraphProperties?.SuppressAutoHyphens);
        Assert.NotNull(roundTripParagraph.Xml().ParagraphProperties?.ContextualSpacing);
        Assert.NotNull(roundTripParagraph.Xml().ParagraphProperties?.AdjustRightIndent);
        Assert.False(roundTripParagraph.Xml().ParagraphProperties?.SnapToGrid?.Val?.Value ?? true);
        Assert.False(roundTripParagraph.Xml().ParagraphProperties?.WidowControl?.Val?.Value ?? true);
        Assert.Equal(2, roundTripParagraph.Xml().ParagraphProperties?.OutlineLevel?.Val?.Value);
        Assert.Equal(120, checked((int?)(roundTripParagraph.LineSpacingBefore?.ToTwips())));
        Assert.Equal(240, checked((int?)(roundTripParagraph.LineSpacingAfter?.ToTwips())));
        Assert.True(roundTripParagraph.Xml().ParagraphProperties?.SpacingBetweenLines?.BeforeAutoSpacing?.Value ?? false);
        Assert.False(roundTripParagraph.Xml().ParagraphProperties?.SpacingBetweenLines?.AfterAutoSpacing?.Value ?? true);
        Assert.Equal(360, roundTripParagraph.NativeLineSpacingValue);
        Assert.Equal(WordLineSpacingRule.Exact, roundTripParagraph.NativeLineSpacingRule);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Applies_Paragraph_Layout_Controls() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Layout")
            .Pagination(pageBreakBefore: true, keepWithNext: true, keepLinesTogether: true, widowControl: true, suppressLineNumbers: true, autoHyphenation: false)
            .ContextualSpacing()
            .AdjustRightIndent()
            .SnapToLineGrid(false)
            .OutlineLevel(3)
            .ParagraphSpacing(before: OfficeLength.Points(9), after: OfficeLength.Points(15), beforeAuto: false, afterAuto: true)
            .LineSpacing(RtfLineSpacing.Multiple(2));

        using WordDocument word = document.ToWord();

        WordParagraph paragraph = Assert.Single(word.Paragraphs);
        Assert.True(paragraph.PageBreakBefore);
        Assert.True(paragraph.KeepWithNext);
        Assert.True(paragraph.KeepLinesTogether);
        Assert.NotNull(paragraph.Xml().ParagraphProperties?.SuppressLineNumbers);
        Assert.NotNull(paragraph.Xml().ParagraphProperties?.SuppressAutoHyphens);
        Assert.NotNull(paragraph.Xml().ParagraphProperties?.ContextualSpacing);
        Assert.NotNull(paragraph.Xml().ParagraphProperties?.AdjustRightIndent);
        Assert.False(paragraph.Xml().ParagraphProperties?.SnapToGrid?.Val?.Value ?? true);
        Assert.True(paragraph.Xml().ParagraphProperties?.WidowControl?.Val?.Value ?? false);
        Assert.Equal(3, paragraph.Xml().ParagraphProperties?.OutlineLevel?.Val?.Value);
        Assert.Equal(180, checked((int?)(paragraph.LineSpacingBefore?.ToTwips())));
        Assert.Equal(300, checked((int?)(paragraph.LineSpacingAfter?.ToTwips())));
        Assert.False(paragraph.Xml().ParagraphProperties?.SpacingBetweenLines?.BeforeAutoSpacing?.Value ?? true);
        Assert.True(paragraph.Xml().ParagraphProperties?.SpacingBetweenLines?.AfterAutoSpacing?.Value ?? false);
        Assert.Equal(480, paragraph.NativeLineSpacingValue);
        Assert.Equal(WordLineSpacingRule.Auto, paragraph.NativeLineSpacingRule);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Applies_Paragraph_Alignment_And_Indents() {
        const string rtf = @"{\rtf1\ansi\pard\qc Centred.\par\pard\qr Right.\par\pard\qj Justified.\par\pard\li720\ri360\fi-360 Indented.\par}";

        RtfReadResult result = RtfDocument.Parse(rtf);
        using WordDocument word = result.Document.ToWord();

        Assert.Equal(4, word.Paragraphs.Count);
        Assert.Equal(WordParagraphAlignment.Center, word.Paragraphs[0].ParagraphAlignment);
        Assert.Equal(WordParagraphAlignment.Right, word.Paragraphs[1].ParagraphAlignment);
        Assert.Equal(WordParagraphAlignment.Both, word.Paragraphs[2].ParagraphAlignment);
        Assert.Null(word.Paragraphs[3].ParagraphAlignment);
        Assert.Equal(720, checked((int?)(word.Paragraphs[3].IndentationBefore?.ToTwips())));
        Assert.Equal(360, checked((int?)(word.Paragraphs[3].IndentationAfter?.ToTwips())));
        Assert.Null(checked((int?)(word.Paragraphs[3].IndentationFirstLine?.ToTwips())));
        Assert.Equal(360, checked((int?)(word.Paragraphs[3].IndentationHanging?.ToTwips())));
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Carries_Paragraph_Alignment_And_Indents() {
        using WordDocument word = WordDocument.Create();
        WordParagraph centred = word.AddParagraph("Centred");
        centred.ParagraphAlignment = WordParagraphAlignment.Center;
        WordParagraph justified = word.AddParagraph("Justified");
        justified.ParagraphAlignment = WordParagraphAlignment.Both;
        WordParagraph indented = word.AddParagraph("Indented");
        indented.IndentationBefore = global::OfficeIMO.OfficeLength.Points(36D);
        indented.IndentationAfter = global::OfficeIMO.OfficeLength.Points(18D);
        indented.IndentationHanging = global::OfficeIMO.OfficeLength.Points(18D);

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        Assert.Equal(RtfTextAlignment.Center, rtfDocument.Paragraphs[0].DirectAlignment);
        Assert.Equal(RtfTextAlignment.Justify, rtfDocument.Paragraphs[1].DirectAlignment);
        Assert.Null(rtfDocument.Paragraphs[2].DirectAlignment);
        Assert.Equal(720, rtfDocument.Paragraphs[2].LeftIndentTwips);
        Assert.Equal(360, rtfDocument.Paragraphs[2].RightIndentTwips);
        Assert.Equal(-360, rtfDocument.Paragraphs[2].FirstLineIndentTwips);
        Assert.Contains(@"\qc", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\qj", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\li720", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ri360", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\fi-360", rtf, StringComparison.Ordinal);

        Assert.Equal(3, roundTrip.Paragraphs.Count);
        Assert.Equal(WordParagraphAlignment.Center, roundTrip.Paragraphs[0].ParagraphAlignment);
        Assert.Equal(WordParagraphAlignment.Both, roundTrip.Paragraphs[1].ParagraphAlignment);
        // The Normal style retains the source's unset direct alignment.
        Assert.Null(roundTrip.Paragraphs[2].ParagraphAlignment);
        Assert.Equal(720, checked((int?)(roundTrip.Paragraphs[2].IndentationBefore?.ToTwips())));
        Assert.Equal(360, checked((int?)(roundTrip.Paragraphs[2].IndentationAfter?.ToTwips())));
        Assert.Null(checked((int?)(roundTrip.Paragraphs[2].IndentationFirstLine?.ToTwips())));
        Assert.Equal(360, checked((int?)(roundTrip.Paragraphs[2].IndentationHanging?.ToTwips())));
    }

    [Fact]
    public void Read_Binds_Paragraph_Direction_Without_Leaking() {
        const string rtf = @"{\rtf1\ansi\pard\rtlpar RTL\par\pard Plain\par}";

        RtfReadResult result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtfLossless());
        Assert.Equal(2, result.Document.Paragraphs.Count);
        Assert.Equal(RtfTextDirection.RightToLeft, result.Document.Paragraphs[0].Direction);
        Assert.Null(result.Document.Paragraphs[1].Direction);
    }

    [Fact]
    public void Write_And_Read_Paragraph_Direction_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("RTL").Direction(RtfTextDirection.RightToLeft);
        document.AddParagraph("Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        RtfReadResult result = RtfDocument.Parse(rtf);

        Assert.Contains(@"\pard\rtlpar\ql RTL", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pard\ql Plain", rtf, StringComparison.Ordinal);
        Assert.Equal(RtfTextDirection.RightToLeft, result.Document.Paragraphs[0].Direction);
        Assert.Null(result.Document.Paragraphs[1].Direction);
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Carries_Paragraph_Direction() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("RTL");
        paragraph.BiDi = true;

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal(RtfTextDirection.RightToLeft, rtfParagraph.Direction);
        Assert.Contains(@"\rtlpar", rtf, StringComparison.Ordinal);
        Assert.True(Assert.Single(roundTrip.Paragraphs).BiDi);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Paragraph_Direction() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("RTL").Direction(RtfTextDirection.RightToLeft);

        using WordDocument word = document.ToWord();

        Assert.True(Assert.Single(word.Paragraphs).BiDi);
    }

    [Fact]
    public void Read_Binds_Paragraph_Frame_Positioning_Without_Leaking() {
        const string rtf = @"{\rtf1\ansi\pard\absw5040\absh-720\phpg\posxc\pvpg\posyt\abslock\absnoovrlp0\nowrap\dxfrtext173\dfrmtxtx240\dfrmtxty360\overlay\dropcapli3\dropcapt2 Framed\par\pard Plain\par}";

        RtfReadResult result = RtfDocument.Parse(rtf);

        Assert.Equal(rtf, result.ToRtfLossless());
        Assert.Equal(2, result.Document.Paragraphs.Count);
        RtfParagraph framed = result.Document.Paragraphs[0];
        Assert.Equal("Framed", framed.ToPlainText());
        Assert.True(framed.Frame.HasAnyValue);
        Assert.Equal(5040, framed.Frame.WidthTwips);
        Assert.Equal(-720, framed.Frame.HeightTwips);
        Assert.Equal(RtfParagraphFrameHorizontalAnchor.Page, framed.Frame.HorizontalAnchor);
        Assert.Equal(RtfParagraphFrameHorizontalPosition.Center, framed.Frame.HorizontalPosition);
        Assert.Null(framed.Frame.HorizontalPositionTwips);
        Assert.Equal(RtfParagraphFrameVerticalAnchor.Page, framed.Frame.VerticalAnchor);
        Assert.Equal(RtfParagraphFrameVerticalPosition.Top, framed.Frame.VerticalPosition);
        Assert.Null(framed.Frame.VerticalPositionTwips);
        Assert.True(framed.Frame.AnchorLocked);
        Assert.False(framed.Frame.NoOverlap);
        Assert.True(framed.Frame.NoWrap);
        Assert.Equal(173, framed.Frame.TextWrapDistanceTwips);
        Assert.Equal(240, framed.Frame.TextWrapDistanceHorizontalTwips);
        Assert.Equal(360, framed.Frame.TextWrapDistanceVerticalTwips);
        Assert.True(framed.Frame.OverlayText);
        Assert.Equal(3, framed.Frame.DropCapLines);
        Assert.Equal(RtfDropCapKind.Margin, framed.Frame.DropCapKind);

        RtfParagraph plain = result.Document.Paragraphs[1];
        Assert.Equal("Plain", plain.ToPlainText());
        Assert.False(plain.Frame.HasAnyValue);
    }

    [Fact]
    public void Write_And_Read_Paragraph_Frame_Positioning_Without_Leaking() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Framed").Frame(frame => {
            frame.Size(width: OfficeLength.Points(180), height: OfficeLength.Points(0))
                .Anchors(RtfParagraphFrameHorizontalAnchor.Margin, RtfParagraphFrameVerticalAnchor.Paragraph)
                .Position(RtfParagraphFrameHorizontalPosition.NegativeAbsolute, horizontalOffset: OfficeLength.Points(-9), RtfParagraphFrameVerticalPosition.Absolute, verticalOffset: OfficeLength.Points(36))
                .Wrapping(noWrap: true, allDirections: OfficeLength.Points(6), horizontal: OfficeLength.Points(12), vertical: OfficeLength.Points(18), overlayText: true, noOverlap: true)
                .DropCap(2, RtfDropCapKind.InText);
            frame.AnchorLocked = true;
        });
        document.AddParagraph("Inside").Frame(frame => {
            frame.Anchors(RtfParagraphFrameHorizontalAnchor.Column, RtfParagraphFrameVerticalAnchor.Margin)
                .Position(RtfParagraphFrameHorizontalPosition.Inside, null, RtfParagraphFrameVerticalPosition.Outside, null);
        });
        document.AddParagraph("Plain");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        RtfReadResult read = RtfDocument.Parse(rtf);

        Assert.Contains(@"\absw3600\absh0\phmrg\posnegx-180\pvpara\posy720\abslock\absnoovrlp1\nowrap\dxfrtext120\dfrmtxtx240\dfrmtxty360\overlay\dropcapli2\dropcapt1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\phcol\posxi\pvmrg\posyout\ql Inside", rtf, StringComparison.Ordinal);
        RtfParagraph framed = read.Document.Paragraphs[0];
        Assert.Equal(3600, framed.Frame.WidthTwips);
        Assert.Equal(0, framed.Frame.HeightTwips);
        Assert.Equal(RtfParagraphFrameHorizontalAnchor.Margin, framed.Frame.HorizontalAnchor);
        Assert.Equal(RtfParagraphFrameHorizontalPosition.NegativeAbsolute, framed.Frame.HorizontalPosition);
        Assert.Equal(-180, framed.Frame.HorizontalPositionTwips);
        Assert.Equal(RtfParagraphFrameVerticalAnchor.Paragraph, framed.Frame.VerticalAnchor);
        Assert.Equal(RtfParagraphFrameVerticalPosition.Absolute, framed.Frame.VerticalPosition);
        Assert.Equal(720, framed.Frame.VerticalPositionTwips);
        Assert.True(framed.Frame.AnchorLocked);
        Assert.True(framed.Frame.NoOverlap);
        Assert.True(framed.Frame.NoWrap);
        Assert.Equal(120, framed.Frame.TextWrapDistanceTwips);
        Assert.Equal(240, framed.Frame.TextWrapDistanceHorizontalTwips);
        Assert.Equal(360, framed.Frame.TextWrapDistanceVerticalTwips);
        Assert.True(framed.Frame.OverlayText);
        Assert.Equal(2, framed.Frame.DropCapLines);
        Assert.Equal(RtfDropCapKind.InText, framed.Frame.DropCapKind);

        RtfParagraph inside = read.Document.Paragraphs[1];
        Assert.Equal(RtfParagraphFrameHorizontalAnchor.Column, inside.Frame.HorizontalAnchor);
        Assert.Equal(RtfParagraphFrameHorizontalPosition.Inside, inside.Frame.HorizontalPosition);
        Assert.Equal(RtfParagraphFrameVerticalAnchor.Margin, inside.Frame.VerticalAnchor);
        Assert.Equal(RtfParagraphFrameVerticalPosition.Outside, inside.Frame.VerticalPosition);

        Assert.False(read.Document.Paragraphs[2].Frame.HasAnyValue);
    }
}
