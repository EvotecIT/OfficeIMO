using OfficeIMO.Rtf;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Wordprocessing;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public partial class WordRtfConverterTests {
    [Fact]
    public void Word_Rtf_Bridge_Carries_Tables_As_Table_Blocks_In_Document_Order() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Before");
        WordTable table = word.AddTable(2, 2);
        table.CheckTableProperties();
        table.Edit(xml => xml.TableProperties!.TableCellMarginDefault = new TableCellMarginDefault {
            TableCellLeftMargin = new TableCellLeftMargin { Width = 300, Type = TableWidthValues.Dxa },
            TableCellRightMargin = new TableCellRightMargin { Width = 300, Type = TableWidthValues.Dxa }
        });
        table.Edit(xml => xml.TableProperties.TableIndentation = new TableIndentation { Width = 1020, Type = TableWidthUnitValues.Dxa });
        table.Rows[0].Cells[0].AddParagraph("A1", removeExistingParagraphs: true);
        table.Rows[0].Cells[1].AddParagraph("B1", removeExistingParagraphs: true);
        table.Rows[1].Cells[0].AddParagraph("A2", removeExistingParagraphs: true);
        table.Rows[1].Cells[1].AddParagraph("B2", removeExistingParagraphs: true);
        table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1800) * 635)));
        table.Rows[0].Cells[1].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(3000) * 635)));
        word.AddParagraph("After");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        Assert.Collection(rtfDocument.Blocks,
            block => Assert.Equal("Before", Assert.IsType<RtfParagraph>(block).ToPlainText()),
            block => {
                RtfTable rtfTable = Assert.IsType<RtfTable>(block);
                Assert.Equal(2, rtfTable.Rows.Count);
                Assert.Equal("A1", rtfTable.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
                Assert.Equal("B2", rtfTable.Rows[1].Cells[1].Paragraphs[0].ToPlainText());
                Assert.Equal(300, rtfTable.Rows[0].CellGapTwips);
                Assert.Equal(300, rtfTable.Rows[1].CellGapTwips);
                Assert.Equal(1020, rtfTable.Rows[0].LeftIndentTwips);
                Assert.Equal(1020, rtfTable.Rows[1].LeftIndentTwips);
                Assert.Equal(1800, rtfTable.Rows[0].Cells[0].RightBoundaryTwips);
                Assert.Equal(4800, rtfTable.Rows[0].Cells[1].RightBoundaryTwips);
                Assert.Equal(RtfTableWidthUnit.Twips, rtfTable.Rows[0].Cells[0].PreferredWidthUnit);
                Assert.Equal(1800, rtfTable.Rows[0].Cells[0].PreferredWidthValue);
                Assert.Equal(RtfTableWidthUnit.Twips, rtfTable.Rows[0].Cells[1].PreferredWidthUnit);
                Assert.Equal(3000, rtfTable.Rows[0].Cells[1].PreferredWidthValue);
            },
            block => Assert.Equal("After", Assert.IsType<RtfParagraph>(block).ToPlainText()));
        Assert.Contains(@"\trowd", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trgaph300", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trleft1020", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clftsWidth3\clwWidth1800\cellx1800", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clftsWidth3\clwWidth3000\cellx4800", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\cellx1800", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\cellx4800", rtf, StringComparison.Ordinal);

        WordTable roundTripTable = Assert.Single(roundTrip.Tables);
        Assert.Null(roundTripTable.Xml().TableProperties?.TableCellSpacing);
        Assert.Equal((short?)300, roundTripTable.Xml().TableProperties?.TableCellMarginDefault?.TableCellLeftMargin?.Width?.Value);
        Assert.Equal((short?)300, roundTripTable.Xml().TableProperties?.TableCellMarginDefault?.TableCellRightMargin?.Width?.Value);
        Assert.Equal(1020, roundTripTable.Xml().TableProperties?.TableIndentation?.Width?.Value);
        Assert.Equal(WordTableWidthKind.Length, roundTripTable.Rows[0].Cells[0].Width?.Kind);
        Assert.Equal(1800, roundTripTable.Rows[0].Cells[0].Width?.ToNativeValue());
        Assert.Equal(WordTableWidthKind.Length, roundTripTable.Rows[0].Cells[1].Width?.Kind);
        Assert.Equal(3000, roundTripTable.Rows[0].Cells[1].Width?.ToNativeValue());
        Assert.Equal("A1", GetCellText(roundTripTable, 0, 0));
        Assert.Equal("B1", GetCellText(roundTripTable, 0, 1));
        Assert.Equal("A2", GetCellText(roundTripTable, 1, 0));
        Assert.Equal("B2", GetCellText(roundTripTable, 1, 1));
    }

    [Fact]
    public void Word_Rtf_Reports_CellSpacing_Without_Reinterpreting_As_Gap() {
        using WordDocument word = WordDocument.Create();
        WordTable table = word.AddTable(1, 1);
        table.CheckTableProperties();
        table.Edit(xml => xml.TableProperties!.TableCellSpacing = new TableCellSpacing { Width = "300", Type = TableWidthUnitValues.Dxa });
        table.Rows[0].Cells[0].AddParagraph("SPACED", removeExistingParagraphs: true);

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        RtfTable converted = Assert.Single(result.Value.Blocks.OfType<RtfTable>());
        Assert.Null(Assert.Single(converted.Rows).CellGapTwips);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "WordRtfTableCellSpacingOmitted");
        Assert.True(result.Report.HasLoss);
        Assert.Equal("SPACED", converted.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
        Assert.Equal("300", table.Xml().TableProperties.TableCellSpacing.Width?.Value);
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Table_Blocks_As_Word_Tables() {
        RtfDocument rtfDocument = RtfDocument.Create();
        rtfDocument.AddParagraph("Before");
        RtfTable table = rtfDocument.AddTable(0, 1);
        RtfTableRow row = table.AddRow();
        row.CellGap(OfficeLength.Points(15));
        row.LeftIndent(OfficeLength.Points(36));
        RtfTableCell firstCell = row.AddCell(OfficeLength.Points(120));
        firstCell.PreferredWidth(RtfTableWidth.Length(OfficeLength.Points(90)));
        firstCell.NoWrap();
        firstCell.FitText();
        RtfParagraph firstParagraph = firstCell.AddParagraph("Left ");
        firstParagraph.AddText("bold").Bold();
        RtfTableCell secondCell = row.AddCell(OfficeLength.Points(240));
        secondCell.PreferredWidth(RtfTableWidth.Length(OfficeLength.Points(150)));
        secondCell.AddParagraph("Right");
        rtfDocument.AddParagraph("After");

        using WordDocument word = rtfDocument.ToWord();
        RtfDocument roundTrip = word.ToRtf();

        WordTable wordTable = Assert.Single(word.Tables);
        Assert.Null(wordTable.Xml().TableProperties?.TableCellSpacing);
        Assert.Equal((short?)300, wordTable.Xml().TableProperties?.TableCellMarginDefault?.TableCellLeftMargin?.Width?.Value);
        Assert.Equal((short?)300, wordTable.Xml().TableProperties?.TableCellMarginDefault?.TableCellRightMargin?.Width?.Value);
        Assert.Equal(720, wordTable.Xml().TableProperties?.TableIndentation?.Width?.Value);
        Assert.Equal(WordTableWidthKind.Length, wordTable.Rows[0].Cells[0].Width?.Kind);
        Assert.Equal(1800, wordTable.Rows[0].Cells[0].Width?.ToNativeValue());
        Assert.False(wordTable.Rows[0].Cells[0].WrapText);
        Assert.True(wordTable.Rows[0].Cells[0].FitText);
        Assert.Equal(WordTableWidthKind.Length, wordTable.Rows[0].Cells[1].Width?.Kind);
        Assert.Equal(3000, wordTable.Rows[0].Cells[1].Width?.ToNativeValue());
        Assert.Equal("Left bold", GetCellText(wordTable, 0, 0));
        Assert.Equal("Right", GetCellText(wordTable, 0, 1));
        Assert.Contains(wordTable.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.Text == "bold" && paragraph.Bold);
        Assert.Collection(roundTrip.Blocks,
            block => Assert.Equal("Before", Assert.IsType<RtfParagraph>(block).ToPlainText()),
            block => {
                RtfTable roundTripTable = Assert.IsType<RtfTable>(block);
                Assert.Equal(300, roundTripTable.Rows[0].CellGapTwips);
                Assert.Equal(720, roundTripTable.Rows[0].LeftIndentTwips);
                Assert.Equal(RtfTableWidthUnit.Twips, roundTripTable.Rows[0].Cells[0].PreferredWidthUnit);
                Assert.Equal(1800, roundTripTable.Rows[0].Cells[0].PreferredWidthValue);
                Assert.True(roundTripTable.Rows[0].Cells[0].NoWrap);
                Assert.True(roundTripTable.Rows[0].Cells[0].FitText);
                Assert.Equal(RtfTableWidthUnit.Twips, roundTripTable.Rows[0].Cells[1].PreferredWidthUnit);
                Assert.Equal(3000, roundTripTable.Rows[0].Cells[1].PreferredWidthValue);
                Assert.Equal("Left bold", roundTripTable.Rows[0].Cells[0].Paragraphs[0].ToPlainText());
            },
            block => Assert.Equal("After", Assert.IsType<RtfParagraph>(block).ToPlainText()));
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Embedded_Picture_Blocks() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        using (var stream = new MemoryStream(png)) {
            word.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "pixel.png", Wrapping = WordTextWrapping.InLineWithText, AltText = "Pixel image" });
        }

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();
        RtfDocument roundTripRtf = roundTrip.ToRtf();

        RtfImage image = Assert.IsType<RtfImage>(Assert.Single(rtfDocument.Blocks));
        Assert.Equal(OfficeImageFormat.Png, image.Format);
        Assert.Equal(png, image.Data);
        Assert.Equal(1, image.SourceWidth);
        Assert.Equal(1, image.SourceHeight);
        Assert.Equal(480, image.DesiredWidthTwips);
        Assert.Equal(240, image.DesiredHeightTwips);
        Assert.Equal("Pixel image", image.AltText);
        Assert.Contains(@"{\pict\pngblip\picw1\pich1\picwgoal480\pichgoal240", rtf, StringComparison.Ordinal);
        Assert.Contains("89504e470d0a1a0a", rtf, StringComparison.Ordinal);

        using WordDocument semanticBridge = rtfDocument.ToWord();
        Assert.Equal("Pixel image", Assert.Single(semanticBridge.Images).AltText);
        WordImage roundTripImage = Assert.Single(roundTrip.Images);
        Assert.Equal(png, roundTripImage.ToBytes());
        RtfImage semanticRoundTripImage = Assert.IsType<RtfImage>(Assert.Single(roundTripRtf.Blocks));
        Assert.Equal(png, semanticRoundTripImage.Data);
        Assert.Equal(480, semanticRoundTripImage.DesiredWidthTwips);
        Assert.Equal(240, semanticRoundTripImage.DesiredHeightTwips);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Embedded_Pictures_In_Paragraph_Order() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Before ");
        using (var stream = new MemoryStream(png)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(24), OfficeIMO.OfficeLength.Pixels(12), new OfficeIMO.Word.WordImageOptions { FileName = "pixel.png", Wrapping = WordTextWrapping.InLineWithText, AltText = "Inline pixel" });
        }

        paragraph.AddText(" after");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();
        RtfDocument semanticRoundTrip = roundTrip.ToRtf();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Collection(rtfParagraph.Inlines,
            inline => Assert.Equal("Before ", Assert.IsType<RtfRun>(inline).Text),
            inline => {
                RtfImage image = Assert.IsType<RtfImage>(inline);
                Assert.Equal(OfficeImageFormat.Png, image.Format);
                Assert.Equal(png, image.Data);
                Assert.Equal(1, image.SourceWidth);
                Assert.Equal(1, image.SourceHeight);
                Assert.Equal(360, image.DesiredWidthTwips);
                Assert.Equal(180, image.DesiredHeightTwips);
                Assert.Equal("Inline pixel", image.AltText);
            },
            inline => Assert.Equal(" after", Assert.IsType<RtfRun>(inline).Text));
        Assert.Contains(@"{\pict\pngblip\picw1\pich1\picwgoal360\pichgoal180", rtf, StringComparison.Ordinal);
        Assert.Equal("Before  after", string.Concat(roundTrip.Paragraphs.Select(item => item.Text)));
        Assert.Single(roundTrip.Images);

        RtfParagraph roundTripParagraph = Assert.Single(semanticRoundTrip.Paragraphs);
        Assert.Collection(roundTripParagraph.Inlines,
            inline => Assert.Equal("Before ", Assert.IsType<RtfRun>(inline).Text),
            inline => Assert.Equal(png, Assert.IsType<RtfImage>(inline).Data),
            inline => Assert.Equal(" after", Assert.IsType<RtfRun>(inline).Text));
    }

    [Fact]
    public void Word_Rtf_Bridge_Accounts_For_Every_Image_In_One_Run() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Before ");
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "first.png", AltText = "First image" });
        }
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "second.png", AltText = "Second image" });
        }
        paragraph.AddLinkedImage(new Uri("https://example.test/external.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), options: new OfficeIMO.Word.WordImageOptions { AltText = "External image" });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();
        RtfParagraph converted = Assert.Single(conversion.Value.Paragraphs);
        Assert.Collection(
            converted.Inlines,
            inline => Assert.Equal("Before ", Assert.IsType<RtfRun>(inline).Text),
            inline => Assert.Equal("First image", Assert.IsType<RtfImage>(inline).AltText),
            inline => Assert.Equal("Second image", Assert.IsType<RtfImage>(inline).AltText));
        RtfConversionDiagnostic omitted = Assert.Single(
            conversion.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, omitted.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Bridge_Copies_Every_Image_In_Pure_Image_Run() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "first.png", AltText = "First image" });
        }
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "second.png", AltText = "Second image" });
        }

        RtfDocument converted = word.ToRtf();

        Assert.Collection(
            converted.Blocks,
            block => Assert.Equal("First image", Assert.IsType<RtfImage>(block).AltText),
            block => Assert.Equal("Second image", Assert.IsType<RtfImage>(block).AltText));
    }

    [Fact]
    public void Word_Rtf_Bridge_Accounts_For_Images_In_Alternate_Content() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "embedded.png", AltText = "Embedded image" });
        }
        paragraph.AddLinkedImage(new Uri("https://example.test/external.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), options: new OfficeIMO.Word.WordImageOptions { AltText = "External image" });

        paragraph.EditRun(runXml => {
            Run run = runXml;
            List<WordDrawing> drawings = run.Elements<WordDrawing>().ToList();
            Assert.Equal(2, drawings.Count);
            foreach (WordDrawing drawing in drawings) drawing.Remove();
            var choice = new AlternateContentChoice { Requires = "wps" };
            choice.Append(drawings);
            run.Append(new AlternateContent(choice));
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.Equal("Embedded image", Assert.IsType<RtfImage>(Assert.Single(conversion.Value.Blocks)).AltText);
        RtfConversionDiagnostic omitted = Assert.Single(
            conversion.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, omitted.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Bridge_Uses_Alternate_Content_Fallback_For_Unsupported_Choice() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "embedded.png", AltText = "Fallback image" });
        }
        paragraph.AddLinkedImage(new Uri("https://example.test/fallback.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), options: new OfficeIMO.Word.WordImageOptions { AltText = "Fallback external image" });

        paragraph.EditRun(runXml => {
            Run run = runXml;
            List<WordDrawing> drawings = run.Elements<WordDrawing>().ToList();
            foreach (WordDrawing drawing in drawings) drawing.Remove();
            var choice = new AlternateContentChoice { Requires = "future" };
            choice.AddNamespaceDeclaration("future", "urn:officeimo:unsupported-word-feature");
            choice.Append(new Run());
            var fallback = new AlternateContentFallback();
            fallback.Append(drawings);
            run.Append(new AlternateContent(choice, fallback));
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.Equal("Fallback image", Assert.IsType<RtfImage>(Assert.Single(conversion.Value.Blocks)).AltText);
        RtfConversionDiagnostic omitted = Assert.Single(
            conversion.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, omitted.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Rtf_Word_Bridge_Normalizes_Raw_Dib_To_Png() {
        RtfDocument rtf = RtfDocument.Create();
        rtf.AddImage(CreateOnePixelDib(), options: new RtfImageOptions { Format = OfficeImageFormat.Dib });

        RtfConversionResult<WordDocument> conversion = rtf.ConvertToWordWithEvidence();
        using WordDocument word = conversion.Value;

        WordImage image = Assert.Single(word.Images);
        Assert.Equal(OfficeImageFormat.Png, OfficeImageReader.Identify(image.ToBytes()).Format);
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "RtfWordDibImagesNormalized" &&
            diagnostic.Action == RtfConversionAction.Substituted);
    }

    [Fact]
    public void Rtf_Word_Bridge_Omits_Png_With_Corrupt_Compressed_Payload() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        int idatOffset = FindRtfTestPngChunk(png, "IDAT");
        int length = ReadRtfTestBigEndianInt32(png, idatOffset);
        png[idatOffset + 8 + length - 1] ^= 0x01;
        WriteRtfTestPngChunkCrc(png, idatOffset, length);
        RtfDocument rtf = RtfDocument.Create();
        rtf.AddImage(png, options: new RtfImageOptions { Format = OfficeImageFormat.Png });

        RtfConversionResult<WordDocument> conversion = rtf.ConvertToWordWithEvidence();
        using WordDocument word = conversion.Value;

        Assert.Empty(word.Images);
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "RtfWordImagesOmitted" &&
            diagnostic.Action == RtfConversionAction.Omitted);
    }

    [Fact]
    public void Rtf_Word_Bridge_Omits_Jpeg_Without_Scan_Data() {
        byte[] markerOnlyJpeg = {
            0xFF, 0xD8,
            0xFF, 0xC0, 0x00, 0x0B, 0x08, 0x00, 0x01, 0x00, 0x01, 0x01, 0x01, 0x11, 0x00,
            0xFF, 0xDA, 0x00, 0x08, 0x01, 0x01, 0x00, 0x00, 0x3F, 0x00,
            0xFF, 0xD9
        };
        RtfDocument rtf = RtfDocument.Create();
        rtf.AddImage(markerOnlyJpeg, options: new RtfImageOptions { Format = OfficeImageFormat.Jpeg });

        RtfConversionResult<WordDocument> conversion = rtf.ConvertToWordWithEvidence();
        using WordDocument word = conversion.Value;

        Assert.Empty(word.Images);
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "RtfWordImagesOmitted" &&
            diagnostic.Action == RtfConversionAction.Omitted);
    }

    [Fact]
    public void Word_Rtf_Bridge_Normalizes_Bmp_To_Png() {
        byte[] bmp = CreateOnePixelBmp();
        using WordDocument word = WordDocument.Create();
        using (var stream = new MemoryStream(bmp, writable: false)) {
            word.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "pixel.bmp" });
        }

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();
        RtfImage image = Assert.IsType<RtfImage>(Assert.Single(conversion.Value.Blocks));

        Assert.Equal(OfficeImageFormat.Png, image.Format);
        Assert.Equal(OfficeImageFormat.Png, OfficeImageReader.Identify(image.Data).Format);
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "WordRtfImagesNormalized" &&
            diagnostic.Action == RtfConversionAction.Substituted);
    }

    [Fact]
    public void Word_Rtf_Bridge_Reports_Animated_Gif_Flattening() {
        byte[] gif = CreateTwoFrameGifForRtfBridge();
        Assert.True(OfficeImageReader.TryValidateContent(gif, "animated.gif", out _));
        using WordDocument word = WordDocument.Create();
        using (var stream = new MemoryStream(gif, writable: false)) {
            word.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "animated.gif" });
        }

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();
        RtfImage image = Assert.IsType<RtfImage>(Assert.Single(conversion.Value.Blocks));

        Assert.Equal(OfficeImageFormat.Png, image.Format);
        RtfConversionDiagnostic flattened = Assert.Single(
            conversion.Report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "WordRtfImageAnimationFlattened");
        Assert.Equal(RtfConversionAction.Flattened, flattened.Action);
        Assert.Equal(1, flattened.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Use_Content_Not_Display_File_Extension() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] bmp = CreateOnePixelBmp();
        using WordDocument word = WordDocument.Create();
        using (var stream = new MemoryStream(png, writable: false)) {
            word.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "png-content.jpg" });
        }
        using (var stream = new MemoryStream(bmp, writable: false)) {
            word.AddParagraph().AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "bmp-content.png" });
        }

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesNormalized");
        Assert.Equal(1, diagnostic.Count);
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Include_Footnote_And_Endnote_Stories() {
        using WordDocument word = WordDocument.Create();
        WordParagraph footnoteReference = word.AddParagraph("Footnote anchor").AddFootnote("Footnote body").Paragraph;
        WordParagraph endnoteReference = word.AddParagraph("Endnote anchor").AddEndnote("Endnote body").Paragraph;
        footnoteReference.Footnote!.Paragraphs![1].AddLinkedImage(new Uri("https://example.test/footnote.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));
        endnoteReference.Endnote!.Paragraphs![1].AddLinkedImage(new Uri("https://example.test/endnote.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(2, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Report_Images_In_Later_Section_Headers() {
        using WordDocument word = WordDocument.Create();
        word.Sections[0].PageSetup.Header.AddParagraph("First section header");
        WordSection laterSection = word.AddSection(WordSectionBreakType.NextPage);
        WordHeader laterHeader = laterSection.PageSetup.Header;
        laterHeader.AddParagraph().AddLinkedImage(new Uri("https://example.test/later-section-header.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Keeps_Images_Of_Header_Tables_And_Reports_The_Flattened_Table() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        using WordDocument word = WordDocument.Create();
        WordTableCell cell = word.Sections[0].PageSetup.Header
            .AddTable(1, 1)
            .Rows[0]
            .Cells[0];
        using (var stream = new MemoryStream(png, writable: false)) {
            cell.Paragraphs[0].AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "header-table.png" });
        }

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.Single(conversion.Value.HeaderFooters.SelectMany(header => header.Paragraphs).SelectMany(paragraph => paragraph.Inlines).OfType<RtfImage>());
        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfStoryTablesFlattened");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Include_Hyperlink_Image_Runs() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        WordParagraph image = paragraph.AddLinkedImage(new Uri("https://example.test/hyperlink.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16)).Paragraph;
        paragraph.Edit(xml => {
            Run imageRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            imageRun.Remove();
            xml.Append(new Hyperlink(imageRun) { Anchor = "linked-image" });
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Include_Deleted_And_MoveFrom_Image_Runs() {
        using WordDocument word = WordDocument.Create();
        WordParagraph deletedParagraph = word.AddParagraph();
        WordParagraph deletedImage = deletedParagraph.AddLinkedImage(new Uri("https://example.test/deleted.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16)).Paragraph;
        deletedParagraph.Edit(xml => {
            Run deletedRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            deletedRun.Remove();
            xml.Append(new DeletedRun(deletedRun) { Author = "Reviewer" });
        });

        WordParagraph movedParagraph = word.AddParagraph();
        WordParagraph movedImage = movedParagraph.AddLinkedImage(new Uri("https://example.test/moved.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16)).Paragraph;
        movedParagraph.Edit(xml => {
            Run movedRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            movedRun.Remove();
            xml.Append(new MoveFromRun(movedRun) { Author = "Reviewer" });
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(2, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Do_Not_Throw_For_Dangling_Deleted_Image_Relationships() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            paragraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "deleted.png" });
        }
        using WordDocument edited = WordPackageXml.EditSavedAndLoad(word, package => {
            DocumentFormat.OpenXml.Packaging.MainDocumentPart mainPart = package.MainDocumentPart!;
            Run imageRun = mainPart.Document!.Body!.Descendants<Run>()
                .Single(run => run.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Any());
            string relationshipId = imageRun.Descendants<DocumentFormat.OpenXml.Drawing.Blip>().Single().Embed!.Value!;
            mainPart.DeletePart(mainPart.GetPartById(relationshipId));
            OpenXmlElement parent = imageRun.Parent!;
            imageRun.Remove();
            parent.Append(new DeletedRun(imageRun) { Author = "Reviewer" });
        });

        RtfConversionResult<RtfDocument> conversion = edited.ConvertToRtfWithEvidence();

        Assert.NotNull(conversion.Value);
        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Report_Revisions_Skipped_Inside_Inline_Containers() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph linkedParagraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            linkedParagraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "deleted.png" });
        }
        linkedParagraph.Edit(xml => {
            Run deletedRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            deletedRun.Remove();
            xml.Append(new Hyperlink(
            new DeletedRun(deletedRun) { Author = "Reviewer" }) { Anchor = "deleted-image" });
        });

        WordParagraph controlParagraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            controlParagraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "moved.png" });
        }
        controlParagraph.Edit(xml => {
            Run movedRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            movedRun.Remove();
            xml.Append(new SdtRun(
            new SdtProperties(new SdtId { Val = 2077 }),
            new SdtContentRun(
                new MoveFromRun(movedRun) { Author = "Reviewer" })));
        });

        WordParagraph topLevelParagraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            topLevelParagraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "top-level-deleted.png" });
        }
        topLevelParagraph.Edit(xml => {
            Run topLevelDeletedRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            topLevelDeletedRun.Remove();
            xml.Append(
            new DeletedRun(topLevelDeletedRun) { Author = "Reviewer" });
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(2, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Include_Comment_Stories() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("target").AddComment("comment", "Reviewer", "RV");
        WordComment comment = Assert.Single(word.Comments);
        comment.Paragraphs[0].AddLinkedImage(new Uri("https://example.test/comment.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Ignore_Unreferenced_Comment_Stories() {
        using WordDocument word = WordDocument.Create();
        WordParagraph target = word.AddParagraph("target");
        target.AddComment("orphaned comment", "Reviewer", "RV");
        WordComment comment = Assert.Single(word.Comments);
        comment.Paragraphs[0].AddLinkedImage(new Uri("https://example.test/orphaned-comment.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));
        target.Edit(paragraphXml => {
            foreach (CommentRangeStart marker in paragraphXml.Descendants<CommentRangeStart>().ToList()) marker.Remove();
            foreach (CommentRangeEnd marker in paragraphXml.Descendants<CommentRangeEnd>().ToList()) marker.Remove();
            foreach (CommentReference marker in paragraphXml.Descendants<CommentReference>().ToList()) marker.Remove();
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "WordRtfImagesOmitted");
    }

    [Fact]
    public void Word_Rtf_Element_Diagnostics_Ignore_Unreferenced_Comment_Stories() {
        using WordDocument word = WordDocument.Create();
        WordParagraph target = word.AddParagraph("target");
        target.AddComment("orphaned comment", "Reviewer", "RV");
        WordComment comment = Assert.Single(word.Comments);
        comment.Paragraphs[0].AddStructuredDocumentTag("unsupported orphan control");
        target.Edit(paragraphXml => {
            foreach (CommentRangeStart marker in paragraphXml.Descendants<CommentRangeStart>().ToList()) marker.Remove();
            foreach (CommentRangeEnd marker in paragraphXml.Descendants<CommentRangeEnd>().ToList()) marker.Remove();
            foreach (CommentReference marker in paragraphXml.Descendants<CommentReference>().ToList()) marker.Remove();
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "WordRtfElementOmitted");
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Ignore_Unreferenced_Note_Stories() {
        using WordDocument word = WordDocument.Create();
        WordParagraph footnoteAnchor = word.AddParagraph("footnote").AddFootnote("orphaned footnote").Paragraph;
        WordParagraph endnoteAnchor = word.AddParagraph("endnote").AddEndnote("orphaned endnote").Paragraph;
        footnoteAnchor.Footnote!.Paragraphs![1].AddLinkedImage(new Uri("https://example.test/orphaned-footnote.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));
        endnoteAnchor.Endnote!.Paragraphs![1].AddLinkedImage(new Uri("https://example.test/orphaned-endnote.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));
        WordPartXml.EditBody(word, body => {
            foreach (FootnoteReference marker in body.Descendants<FootnoteReference>().ToList()) marker.Remove();
            foreach (EndnoteReference marker in body.Descendants<EndnoteReference>().ToList()) marker.Remove();
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "WordRtfImagesOmitted");
    }

    [Fact]
    public void Word_Rtf_Bridge_Preserves_Images_In_Supported_SimpleField_Containers() {
        byte[] png = CreateOnePixelPng();
        using WordDocument word = WordDocument.Create();
        WordParagraph linkedParagraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            linkedParagraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "linked-field.png" });
        }
        linkedParagraph.Edit(xml => {
            Run linkedRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            linkedRun.Remove();
            xml.Append(new SimpleField(
            new Hyperlink(linkedRun) { Anchor = "field-link" }) { Instruction = " REF linked " });
        });

        WordParagraph controlledParagraph = word.AddParagraph();
        using (var stream = new MemoryStream(png, writable: false)) {
            controlledParagraph.AddImage(stream, OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16), new OfficeIMO.Word.WordImageOptions { FileName = "controlled-field.png" });
        }
        controlledParagraph.Edit(xml => {
            Run controlledRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            controlledRun.Remove();
            xml.Append(new SimpleField(
            new SdtRun(
                new SdtProperties(new SdtId { Val = 2201 }),
                new SdtContentRun(controlledRun))) { Instruction = " REF controlled " });
        });

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfField linkedField = Assert.Single(conversion.Value.Paragraphs[0].Inlines.OfType<RtfField>());
        RtfField hyperlink = Assert.Single(linkedField.Result.Inlines.OfType<RtfField>());
        Assert.Single(hyperlink.Result.Inlines.OfType<RtfImage>());
        RtfField controlledField = Assert.Single(conversion.Value.Paragraphs[1].Inlines.OfType<RtfField>());
        Assert.Single(controlledField.Result.Inlines.OfType<RtfImage>());
        Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "WordRtfImagesOmitted");
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Report_Images_Discarded_From_Complex_Field_Instructions() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.Edit(xml => xml.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin })));
        WordParagraph image = paragraph.AddLinkedImage(new Uri("https://example.test/field-instruction.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16)).Paragraph;
        paragraph.Edit(xml => {
            Run imageRun = xml.Elements<Run>().Last(run => run.Descendants<WordDrawing>().Any());
            imageRun.Remove();
            xml.Append(imageRun);
        });
        paragraph.Edit(xml => xml.Append(
            new Run(new FieldCode(" REF target ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new Text("visible result")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End })));

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        Assert.Empty(conversion.Value.Paragraphs.SelectMany(item => item.Inlines).OfType<RtfImage>());
        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Word_Rtf_Image_Diagnostics_Report_Images_Discarded_From_Unterminated_Complex_Field_Results() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.Edit(xml => xml.Append(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" REF target ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate })));
        paragraph.AddLinkedImage(new Uri("https://example.test/unterminated-field.png"), OfficeIMO.OfficeLength.Pixels(16), OfficeIMO.OfficeLength.Pixels(16));

        RtfConversionResult<RtfDocument> conversion = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "WordRtfImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    [Fact]
    public void Rtf_Word_Image_Diagnostics_Include_Referenced_Note_Stories() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        int idatOffset = FindRtfTestPngChunk(png, "IDAT");
        int length = ReadRtfTestBigEndianInt32(png, idatOffset);
        png[idatOffset + 8 + length - 1] ^= 0x01;
        WriteRtfTestPngChunkCrc(png, idatOffset, length);
        RtfDocument rtf = RtfDocument.Create();
        RtfRun reference = rtf.AddParagraph().AddText("note");
        var note = new RtfNote(RtfNoteKind.Footnote);
        note.AddParagraph().AddImage(png, options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        reference.Note = note;

        RtfConversionResult<WordDocument> conversion = rtf.ConvertToWordWithEvidence();
        using WordDocument word = conversion.Value;

        Assert.Empty(word.Images);
        RtfConversionDiagnostic diagnostic = Assert.Single(
            conversion.Report.NativeDiagnostics,
            item => item.Code == "RtfWordImagesOmitted");
        Assert.Equal(1, diagnostic.Count);
        Assert.Throws<RtfConversionLossException>(() => conversion.ThrowIfLoss());
    }

    private static byte[] CreateOnePixelDib() {
        byte[] dib = new byte[44];
        WriteLittleEndianInt32(dib, 0, 40);
        WriteLittleEndianInt32(dib, 4, 1);
        WriteLittleEndianInt32(dib, 8, 1);
        dib[12] = 1;
        dib[14] = 24;
        WriteLittleEndianInt32(dib, 20, 4);
        dib[40] = 0x33;
        dib[41] = 0x22;
        dib[42] = 0x11;
        return dib;
    }

    private static byte[] CreateOnePixelBmp() {
        byte[] dib = CreateOnePixelDib();
        byte[] bmp = new byte[dib.Length + 14];
        bmp[0] = (byte)'B';
        bmp[1] = (byte)'M';
        WriteLittleEndianInt32(bmp, 2, bmp.Length);
        WriteLittleEndianInt32(bmp, 10, 54);
        Buffer.BlockCopy(dib, 0, bmp, 14, dib.Length);
        return bmp;
    }

    private static void WriteLittleEndianInt32(byte[] bytes, int offset, int value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    private static int FindRtfTestPngChunk(byte[] bytes, string expectedType) {
        int offset = 8;
        while (offset + 12 <= bytes.Length) {
            int length = ReadRtfTestBigEndianInt32(bytes, offset);
            if (System.Text.Encoding.ASCII.GetString(bytes, offset + 4, 4) == expectedType) return offset;
            offset += 12 + length;
        }
        throw new InvalidDataException("PNG chunk was not found.");
    }

    private static int ReadRtfTestBigEndianInt32(byte[] bytes, int offset) =>
        (bytes[offset] << 24) | (bytes[offset + 1] << 16) | (bytes[offset + 2] << 8) | bytes[offset + 3];

    private static void WriteRtfTestPngChunkCrc(byte[] bytes, int chunkOffset, int length) {
        uint crc = 0xFFFFFFFFU;
        for (int index = chunkOffset + 4; index < chunkOffset + 8 + length; index++) {
            crc ^= bytes[index];
            for (int bit = 0; bit < 8; bit++) {
                crc = (crc & 1U) != 0 ? 0xEDB88320U ^ (crc >> 1) : crc >> 1;
            }
        }
        crc ^= 0xFFFFFFFFU;
        int offset = chunkOffset + 8 + length;
        bytes[offset] = (byte)(crc >> 24);
        bytes[offset + 1] = (byte)(crc >> 16);
        bytes[offset + 2] = (byte)(crc >> 8);
        bytes[offset + 3] = (byte)crc;
    }

    private static byte[] CreateTwoFrameGifForRtfBridge() {
        byte[] headerAndPalette = {
            (byte)'G', (byte)'I', (byte)'F', (byte)'8', (byte)'9', (byte)'a',
            1, 0, 1, 0, 0x91, 0, 0,
            255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255
        };
        byte[] firstFrame = {
            0x2C, 0, 0, 0, 0, 1, 0, 1, 0, 0,
            2, 2, 0x44, 0x01, 0
        };
        byte[] secondFrame = {
            0x2C, 0, 0, 0, 0, 1, 0, 1, 0, 0,
            2, 2, 0x4C, 0x01, 0
        };
        return headerAndPalette.Concat(firstFrame).Concat(secondFrame).Append((byte)0x3B).ToArray();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Word_Rtf_Bridge_Carries_Table_Row_And_Cell_Formatting(bool themeBacked) {
        using WordDocument word = WordDocument.Create();
        WordTable table = word.AddTable(2, 3);
        table.Alignment = OfficeHorizontalAlignment.Center;
        table.Width = WordTableWidth.Percent((4250) / 50d);
        table.Rows[0].RepeatHeaderRow = true;
        table.Rows[0].AllowRowBreakAcrossPages = false;
        table.Rows[0].Height = global::OfficeIMO.OfficeLength.Points(32D);
        table.Rows[0].Cells[0].HorizontalMerge = WordCellMerge.Restart;
        table.Rows[0].Cells[1].HorizontalMerge = WordCellMerge.Continue;
        table.Rows[0].Cells[0].VerticalMerge = WordCellMerge.Restart;
        table.Rows[1].Cells[0].VerticalMerge = WordCellMerge.Continue;
        table.Rows[0].Cells[0].VerticalAlignment = OfficeTextVerticalAlignment.Center;
        table.Rows[0].Cells[0].TextDirection = WordTextDirection.TopToBottomRightToLeftRotated;
        table.Rows[0].Cells[0].Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(1800) * 635)));
        table.Rows[0].Cells[0].WrapText = false;
        table.Rows[0].Cells[0].FitText = true;
        table.Rows[1].Cells[2].VerticalAlignment = OfficeTextVerticalAlignment.Bottom;
        table.Rows[0].Cells[0].FillColor = OfficeColor.Parse("E6F2FF");
        table.Rows[0].Cells[0].ShadingPattern = WordShadingPattern.Percent37;
        table.Rows[0].Cells[0].Edit(cell => cell.TableCellProperties!.Shading!.Color = "00AA55");
        if (themeBacked) {
            WordPartXml.EditTheme(word, theme => {
                A.ColorScheme scheme = theme.ThemeElements!.ColorScheme!;
                scheme.Accent1Color = new A.Accent1Color(new A.RgbColorModelHex { Val = "E6F2FF" });
                scheme.Accent2Color = new A.Accent2Color(new A.RgbColorModelHex { Val = "00AA55" });
            });
            table.Rows[0].Cells[0].Edit(cell => {
                Shading shading = cell.TableCellProperties!.Shading!;
                shading.Fill = "112233";
                shading.Color = "445566";
                shading.ThemeFill = ThemeColorValues.Accent1;
                shading.ThemeColor = ThemeColorValues.Accent2;
            });
        }
        table.Rows[0].Cells[0].PaddingTop = global::OfficeIMO.OfficeLength.Points(6D);
        table.Rows[0].Cells[0].PaddingLeft = global::OfficeIMO.OfficeLength.Points(9D);
        table.Rows[0].Cells[0].PaddingBottom = global::OfficeIMO.OfficeLength.Points(12D);
        table.Rows[0].Cells[0].PaddingRight = global::OfficeIMO.OfficeLength.Points(15D);
        table.Rows[0].Cells[0].Borders.TopStyle = WordBorderStyle.Single;
        table.Rows[0].Cells[0].Borders.TopSize = global::OfficeIMO.OfficeLength.Points(1.5);
        table.Rows[0].Cells[0].Borders.TopColor = OfficeColor.Parse("4472C4");
        table.Rows[0].Cells[0].Borders.LeftStyle = WordBorderStyle.Double;
        table.Rows[0].Cells[0].Borders.LeftSize = global::OfficeIMO.OfficeLength.Points(1);
        table.Rows[0].Cells[0].Borders.LeftColor = OfficeColor.Parse("00AA55");
        table.Rows[0].Cells[0].Borders.TopLeftToBottomRightStyle = WordBorderStyle.Dotted;
        table.Rows[0].Cells[0].Borders.TopLeftToBottomRightSize = global::OfficeIMO.OfficeLength.Points(0.75);
        table.Rows[0].Cells[0].Borders.TopLeftToBottomRightColor = OfficeColor.Parse("4472C4");
        table.Rows[0].Cells[0].Borders.TopRightToBottomLeftStyle = WordBorderStyle.Dashed;
        table.Rows[0].Cells[0].Borders.TopRightToBottomLeftSize = global::OfficeIMO.OfficeLength.Points(1.25);
        table.Rows[0].Cells[0].Borders.TopRightToBottomLeftColor = OfficeColor.Parse("00AA55");
        table.Rows[0].Cells[0].AddParagraph("Merged", removeExistingParagraphs: true);
        table.Rows[1].Cells[0].AddParagraph("Vertical", removeExistingParagraphs: true);

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        using WordDocument roundTrip = RtfDocument.Parse(rtf).ToWord();

        RtfTable rtfTable = Assert.IsType<RtfTable>(Assert.Single(rtfDocument.Blocks));
        Assert.Equal(OfficeHorizontalAlignment.Center, rtfTable.Rows[0].Alignment);
        Assert.Equal(OfficeHorizontalAlignment.Center, rtfTable.Rows[1].Alignment);
        Assert.Equal(RtfTableWidthUnit.Percent, rtfTable.Rows[0].PreferredWidthUnit);
        Assert.Equal(4250, rtfTable.Rows[0].PreferredWidthValue);
        Assert.Equal(RtfTableWidthUnit.Percent, rtfTable.Rows[1].PreferredWidthUnit);
        Assert.Equal(4250, rtfTable.Rows[1].PreferredWidthValue);
        Assert.True(rtfTable.Rows[0].RepeatHeader);
        Assert.True(rtfTable.Rows[0].KeepTogether);
        Assert.Equal(640, rtfTable.Rows[0].HeightTwips);
        Assert.Equal(RtfTableCellMerge.First, rtfTable.Rows[0].Cells[0].HorizontalMerge);
        Assert.Equal(RtfTableCellMerge.Continue, rtfTable.Rows[0].Cells[1].HorizontalMerge);
        Assert.Equal(RtfTableCellMerge.First, rtfTable.Rows[0].Cells[0].VerticalMerge);
        Assert.Equal(RtfTableCellMerge.Continue, rtfTable.Rows[1].Cells[0].VerticalMerge);
        Assert.Equal(OfficeTextVerticalAlignment.Center, rtfTable.Rows[0].Cells[0].VerticalAlignment);
        Assert.Equal(RtfTableCellTextFlow.TopToBottomRightToLeftVertical, rtfTable.Rows[0].Cells[0].TextFlow);
        Assert.Equal(RtfTableWidthUnit.Twips, rtfTable.Rows[0].Cells[0].PreferredWidthUnit);
        Assert.Equal(1800, rtfTable.Rows[0].Cells[0].PreferredWidthValue);
        Assert.True(rtfTable.Rows[0].Cells[0].NoWrap);
        Assert.True(rtfTable.Rows[0].Cells[0].FitText);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, rtfTable.Rows[1].Cells[2].VerticalAlignment);
        Assert.Equal("#E6F2FF", rtfDocument.GetColor(rtfTable.Rows[0].Cells[0].BackgroundColorIndex!.Value)!.ToString());
        Assert.Equal("#00AA55", rtfDocument.GetColor(rtfTable.Rows[0].Cells[0].ShadingForegroundColorIndex!.Value)!.ToString());
        Assert.Equal(3750, rtfTable.Rows[0].Cells[0].ShadingPatternPercent);
        Assert.Equal(RtfShadingPattern.None, rtfTable.Rows[0].Cells[0].ShadingPattern);
        Assert.Equal(120, rtfTable.Rows[0].Cells[0].PaddingTopTwips);
        Assert.Equal(180, rtfTable.Rows[0].Cells[0].PaddingLeftTwips);
        Assert.Equal(240, rtfTable.Rows[0].Cells[0].PaddingBottomTwips);
        Assert.Equal(300, rtfTable.Rows[0].Cells[0].PaddingRightTwips);
        Assert.Equal(RtfBorderStyle.Single, rtfTable.Rows[0].Cells[0].TopBorder.Style);
        Assert.Equal(OfficeLength.Points(1.5), rtfTable.Rows[0].Cells[0].TopBorder.Width);
        Assert.Equal("#4472C4", rtfDocument.GetColor(rtfTable.Rows[0].Cells[0].TopBorder.ColorIndex!.Value)!.ToString());
        Assert.Equal(RtfBorderStyle.Double, rtfTable.Rows[0].Cells[0].LeftBorder.Style);
        Assert.Equal(OfficeLength.Points(1), rtfTable.Rows[0].Cells[0].LeftBorder.Width);
        Assert.Equal("#00AA55", rtfDocument.GetColor(rtfTable.Rows[0].Cells[0].LeftBorder.ColorIndex!.Value)!.ToString());
        Assert.Equal(RtfBorderStyle.Dotted, rtfTable.Rows[0].Cells[0].TopLeftToBottomRightBorder.Style);
        Assert.Equal(OfficeLength.Points(0.75), rtfTable.Rows[0].Cells[0].TopLeftToBottomRightBorder.Width);
        Assert.Equal("#4472C4", rtfDocument.GetColor(rtfTable.Rows[0].Cells[0].TopLeftToBottomRightBorder.ColorIndex!.Value)!.ToString());
        Assert.Equal(RtfBorderStyle.Dashed, rtfTable.Rows[0].Cells[0].TopRightToBottomLeftBorder.Style);
        Assert.Equal(OfficeLength.Points(1.25), rtfTable.Rows[0].Cells[0].TopRightToBottomLeftBorder.Width);
        Assert.Equal("#00AA55", rtfDocument.GetColor(rtfTable.Rows[0].Cells[0].TopRightToBottomLeftBorder.ColorIndex!.Value)!.ToString());
        Assert.Contains(@"\trqc", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trftsWidth2\trwWidth4250", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trhdr", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\trkeep", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clmgf", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clmrg", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvmgf", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clvmrg", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\cltxtbrlv", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clftsWidth3\clwWidth1800", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clNoWrap\clFitText", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\clcbpat{rtfTable.Rows[0].Cells[0].BackgroundColorIndex}\clcfpat{rtfTable.Rows[0].Cells[0].ShadingForegroundColorIndex}\clshdng3750", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clpadt120\clpadft3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clpadl180\clpadfl3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clpadb240\clpadfb3", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\clpadr300\clpadfr3", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\clbrdrt\brdrs\brdrw30\brdrcf{rtfTable.Rows[0].Cells[0].TopBorder.ColorIndex}", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\clbrdrl\brdrdb\brdrw20\brdrcf{rtfTable.Rows[0].Cells[0].LeftBorder.ColorIndex}", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\cldglu\brdrdot\brdrw15\brdrcf{rtfTable.Rows[0].Cells[0].TopLeftToBottomRightBorder.ColorIndex}", rtf, StringComparison.Ordinal);
        Assert.Contains($@"\cldgll\brdrdash\brdrw25\brdrcf{rtfTable.Rows[0].Cells[0].TopRightToBottomLeftBorder.ColorIndex}", rtf, StringComparison.Ordinal);

        WordTable roundTripTable = Assert.Single(roundTrip.Tables);
        Assert.Equal(OfficeHorizontalAlignment.Center, roundTripTable.Alignment);
        Assert.Equal(WordTableWidthKind.Percent, roundTripTable.Width?.Kind);
        Assert.Equal(4250, roundTripTable.Width?.ToNativeValue());
        Assert.True(roundTripTable.Rows[0].RepeatHeaderRow);
        Assert.False(roundTripTable.Rows[0].AllowRowBreakAcrossPages);
        Assert.Equal(640, checked((int?)(roundTripTable.Rows[0].Height?.ToTwips())));
        Assert.Equal(WordCellMerge.Restart, roundTripTable.Rows[0].Cells[0].HorizontalMerge);
        Assert.Equal(WordCellMerge.Continue, roundTripTable.Rows[0].Cells[1].HorizontalMerge);
        Assert.Equal(WordCellMerge.Restart, roundTripTable.Rows[0].Cells[0].VerticalMerge);
        Assert.Equal(WordCellMerge.Continue, roundTripTable.Rows[1].Cells[0].VerticalMerge);
        Assert.Equal(OfficeTextVerticalAlignment.Center, roundTripTable.Rows[0].Cells[0].VerticalAlignment);
        Assert.Equal(WordTextDirection.TopToBottomRightToLeftRotated, roundTripTable.Rows[0].Cells[0].TextDirection);
        Assert.Equal(WordTableWidthKind.Length, roundTripTable.Rows[0].Cells[0].Width?.Kind);
        Assert.Equal(1800, roundTripTable.Rows[0].Cells[0].Width?.ToNativeValue());
        Assert.False(roundTripTable.Rows[0].Cells[0].WrapText);
        Assert.True(roundTripTable.Rows[0].Cells[0].FitText);
        Assert.Equal(OfficeTextVerticalAlignment.Bottom, roundTripTable.Rows[1].Cells[2].VerticalAlignment);
        Assert.Equal(OfficeColor.Parse("E6F2FF"), roundTripTable.Rows[0].Cells[0].FillColor);
        Assert.Equal("00AA55", roundTripTable.Rows[0].Cells[0].Xml().TableCellProperties?.Shading?.Color?.Value);
        Assert.Equal(WordShadingPattern.Percent37, roundTripTable.Rows[0].Cells[0].ShadingPattern);
        Assert.Equal((short?)120, checked((short?)(roundTripTable.Rows[0].Cells[0].PaddingTop?.ToTwips())));
        Assert.Equal((short?)180, checked((short?)(roundTripTable.Rows[0].Cells[0].PaddingLeft?.ToTwips())));
        Assert.Equal((short?)240, checked((short?)(roundTripTable.Rows[0].Cells[0].PaddingBottom?.ToTwips())));
        Assert.Equal((short?)300, checked((short?)(roundTripTable.Rows[0].Cells[0].PaddingRight?.ToTwips())));
        Assert.Equal(WordBorderStyle.Single, roundTripTable.Rows[0].Cells[0].Borders.TopStyle);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(1.5), roundTripTable.Rows[0].Cells[0].Borders.TopSize);
        Assert.Equal(OfficeColor.Parse("4472C4"), roundTripTable.Rows[0].Cells[0].Borders.TopColor);
        Assert.Equal(WordBorderStyle.Double, roundTripTable.Rows[0].Cells[0].Borders.LeftStyle);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(1), roundTripTable.Rows[0].Cells[0].Borders.LeftSize);
        Assert.Equal(OfficeColor.Parse("00AA55"), roundTripTable.Rows[0].Cells[0].Borders.LeftColor);
        Assert.Equal(WordBorderStyle.Dotted, roundTripTable.Rows[0].Cells[0].Borders.TopLeftToBottomRightStyle);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.75), roundTripTable.Rows[0].Cells[0].Borders.TopLeftToBottomRightSize);
        Assert.Equal(OfficeColor.Parse("4472C4"), roundTripTable.Rows[0].Cells[0].Borders.TopLeftToBottomRightColor);
        Assert.Equal(WordBorderStyle.Dashed, roundTripTable.Rows[0].Cells[0].Borders.TopRightToBottomLeftStyle);
        Assert.Equal(global::OfficeIMO.OfficeLength.Points(1.25), roundTripTable.Rows[0].Cells[0].Borders.TopRightToBottomLeftSize);
        Assert.Equal(OfficeColor.Parse("00AA55"), roundTripTable.Rows[0].Cells[0].Borders.TopRightToBottomLeftColor);
    }
}
