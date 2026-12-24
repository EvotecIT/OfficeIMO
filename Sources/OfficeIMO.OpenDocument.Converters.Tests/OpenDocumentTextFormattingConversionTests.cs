using OfficeIMO.Drawing;
using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;
using OpenXmlSpreadsheetDocument = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument;
using OpenXmlUnderline = DocumentFormat.OpenXml.Spreadsheet.Underline;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OpenDocumentTextFormattingConversionTests {
    [Fact]
    public void WordToOdtShowsPropertyFieldsBeforeTheFirstSave() {
        using WordDocument source = WordDocument.Create();
        source.Properties.Title = "Quarterly";
        source.AddParagraph("Title: ").AddField(WordFieldType.Title);

        Assert.Equal("Title: Quarterly", Assert.Single(source.ToOdt().Paragraphs).Text);
        Assert.Equal("[Document Title]", Assert.Single(source.Fields).Text);
    }

    [Fact]
    public void WordAndOdtPreserveNativeDecorationScriptAndCapsSemantics() {
        using WordDocument source = WordDocument.Create();
        WordParagraph run = source.AddParagraph("Styled");
        run.UnderlineStyle = OfficeTextDecorationStyle.WavyDouble;
        run.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        run.Baseline = OfficeTextBaseline.Superscript;
        run.Capitalization = OfficeCapitalization.SmallCaps;

        OdtDocument persisted = OdtDocument.Load(new MemoryStream(source.ToOdt().ToBytes()));
        OdtSpan odtRun = Assert.Single(Assert.Single(persisted.Paragraphs).Spans);
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, odtRun.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, odtRun.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, odtRun.Baseline);
        Assert.True(odtRun.SmallCaps);

        using WordDocument roundTrip = persisted.ToWord();
        WordRunInfo converted = Assert.Single(Assert.Single(roundTrip.Inspect().Sections
            .SelectMany(section => section.Elements).OfType<WordParagraphInfo>()).Runs);
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, converted.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, converted.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, converted.Baseline);
        Assert.Equal(OfficeCapitalization.SmallCaps, converted.Capitalization);
    }

    [Fact]
    public void WordToOdtResolvesInheritedCapsForSpansAndHyperlinks() {
        using WordDocument source = WordDocument.Create(new MemoryStream());
        WordPartXml.EditStyles(source, stylesXml => {
            W.Styles styles = stylesXml;
            styles.Append(
                new W.Style(
                    new W.StyleName { Val = "Inherited Caps Character" },
                    new W.StyleRunProperties(new W.Caps())) {
                    Type = W.StyleValues.Character,
                    StyleId = "InheritedCapsCharacter",
                    CustomStyle = true
                },
                new W.Style(
                    new W.StyleName { Val = "Inherited Caps Paragraph" },
                    new W.StyleRunProperties(new W.Caps())) {
                    Type = W.StyleValues.Paragraph,
                    StyleId = "InheritedCapsParagraph",
                    CustomStyle = true
                });
            styles.DocDefaults!.RunPropertiesDefault!.RunPropertiesBaseStyle!.SmallCaps = new W.SmallCaps();
        });

        source.AddParagraph("Character").CharacterStyleId("InheritedCapsCharacter");
        source.AddParagraph().AddHyperlink("Hyperlink", new Uri("https://example.test")).Paragraph
            .CharacterStyleId("InheritedCapsCharacter");
        source.AddParagraph("Paragraph").StyleId("InheritedCapsParagraph");
        source.AddParagraph("Default");

        OdtDocument target = source.ToOdt();

        Assert.Equal(OfficeTextCase.Uppercase, Assert.Single(target.Paragraphs[0].Spans).TextCase);
        Assert.Equal(OfficeTextCase.Uppercase, Assert.Single(target.Paragraphs[1].Hyperlinks).TextCase);
        Assert.Equal(OfficeTextCase.Uppercase, Assert.Single(target.Paragraphs[2].Spans).TextCase);
        Assert.True(Assert.Single(target.Paragraphs[3].Spans).SmallCaps);
    }

    [Fact]
    public void PowerPointAndOdpPreserveNativeDecorationScriptAndCapsSemantics() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextRun run = source.AddSlide().AddTextBox("Styled",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40))
            .Paragraphs[0].Runs[0];
        run.UnderlineStyle = OfficeTextDecorationStyle.WavyDouble;
        run.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        run.Subscript();
        run.Capitalization = OfficeCapitalization.SmallCaps;

        OdpDocument persisted = OdpDocument.Load(new MemoryStream(source.ToOdp().ToBytes()));
        OdpRun odpRun = Assert.Single(Assert.IsType<OdpTextBox>(Assert.Single(persisted.Slides[0].Shapes))
            .Paragraphs[0].Runs);
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, odpRun.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, odpRun.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Subscript, odpRun.Baseline);
        Assert.True(odpRun.SmallCaps);

        using PowerPointDocument roundTrip = persisted.ToPowerPoint();
        PowerPointTextRun converted = roundTrip.Slides[0].TextBoxes.Single().Paragraphs[0].Runs[0];
        Assert.Equal(OfficeTextDecorationStyle.WavyDouble, converted.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, converted.StrikethroughStyle);
        Assert.True(converted.BaselinePercent < 0D);
        Assert.Equal(OfficeCapitalization.SmallCaps, converted.Capitalization);
    }

    [Fact]
    public void ExcelAndOdsPreserveCellDecorationAndScriptAndApplyDisplayCase() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelCell cell = source.AddSheet("Data").Cell(1, 1)
            .Value("Styled")
            .UnderlineStyle(OfficeTextDecorationStyle.Double)
            .Strikethrough()
            .Superscript();

        OdsDocument persisted = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes()));
        OdsCell odsCell = persisted.Sheets.Single().Cell(0, 0);
        Assert.Equal(OfficeTextDecorationStyle.Double, odsCell.UnderlineStyle);
        Assert.True(odsCell.Strikethrough);
        Assert.Equal(OfficeTextBaseline.Superscript, odsCell.Baseline);

        odsCell.Text("MiXeD");
        odsCell.TextCase = OfficeTextCase.Lowercase;
        using ExcelDocument roundTrip = OdsDocument.Load(new MemoryStream(persisted.ToBytes())).ToExcel();
        ExcelCellInfo converted = Assert.Single(roundTrip.Inspect().Worksheets.Single().Cells);
        Assert.Equal("mixed", converted.Value);
        Assert.Equal(OfficeTextDecorationStyle.Double, converted.Style!.UnderlineStyle);
        Assert.True(converted.Style.Strikethrough);
        Assert.Equal(OfficeTextBaseline.Superscript, converted.Style.Baseline);
    }

    [Fact]
    public void ExcelExplicitNoUnderlineRemainsNotUnderlinedInOds() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument created = ExcelDocument.Create(path)) {
                created.AddSheet("Data").Cell(1, 1).Value("Plain").Bold();
                created.Save();
            }

            using (OpenXmlSpreadsheetDocument package = OpenXmlSpreadsheetDocument.Open(path, true)) {
                DocumentFormat.OpenXml.Packaging.WorkbookPart workbookPart = package.WorkbookPart
                    ?? throw new InvalidDataException("The test workbook has no workbook part.");
                DocumentFormat.OpenXml.Packaging.WorksheetPart worksheetPart = workbookPart.WorksheetParts.Single();
                DocumentFormat.OpenXml.Spreadsheet.Worksheet worksheet = worksheetPart.Worksheet
                    ?? throw new InvalidDataException("The test workbook has no worksheet.");
                DocumentFormat.OpenXml.Spreadsheet.Cell cell = worksheet
                    .Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single();
                DocumentFormat.OpenXml.Packaging.WorkbookStylesPart stylesPart = workbookPart.WorkbookStylesPart
                    ?? throw new InvalidDataException("The test workbook has no styles part.");
                DocumentFormat.OpenXml.Spreadsheet.Stylesheet stylesheet = stylesPart.Stylesheet
                    ?? throw new InvalidDataException("The test workbook has no stylesheet.");
                DocumentFormat.OpenXml.Spreadsheet.CellFormat format = stylesheet.CellFormats!
                    .Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>()
                    .ElementAt((int)(cell.StyleIndex?.Value ?? 0U));
                DocumentFormat.OpenXml.Spreadsheet.Font font = stylesheet.Fonts!
                    .Elements<DocumentFormat.OpenXml.Spreadsheet.Font>()
                    .ElementAt((int)(format.FontId?.Value ?? 0U));
                font.RemoveAllChildren<OpenXmlUnderline>();
                var underline = new OpenXmlUnderline();
                underline.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute(
                    string.Empty, "val", string.Empty, "none"));
                font.Append(underline);
                stylesheet.Save();
            }

            using ExcelDocument source = ExcelDocument.Load(path);
            ExcelCellStyleInfo authored = source.Sheets[0].Cell(1, 1).GetStyle();
            OdsCell converted = source.ToOds().Sheets.Single().Cell(0, 0);

            Assert.False(authored.Underline);
            Assert.Equal(OfficeTextDecorationStyle.None, authored.UnderlineStyle);
            Assert.NotEqual(true, converted.Underline);
            Assert.True(converted.UnderlineStyle is null or OfficeTextDecorationStyle.None);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void OdtParagraphCapitalizePreservesWordContextAcrossFormattingBoundaries() {
        OdtDocument odt = OdtDocument.Create();
        OdtParagraph paragraph = odt.AddParagraph();
        paragraph.TextCase = OfficeTextCase.Capitalize;
        paragraph.AddRun("he").Bold = true;
        paragraph.AddRun("llo world").Italic = true;

        using WordDocument word = odt.ToWord();
        WordParagraphInfo converted = Assert.Single(word.Inspect().Sections
            .SelectMany(section => section.Elements).OfType<WordParagraphInfo>());

        Assert.Equal("Hello World", converted.Text);
        Assert.Equal(new[] { "He", "llo World" }, converted.Runs.Select(run => run.Text).ToArray());
        Assert.True(converted.Runs[0].Bold);
        Assert.True(converted.Runs[1].Italic);
    }

    [Fact]
    public void OdtParagraphLowercasePreservesFinalSigmaAcrossFormattingBoundaries() {
        OdtDocument odt = OdtDocument.Create();
        odt.Properties.Language = "el-GR";
        OdtParagraph paragraph = odt.AddParagraph();
        paragraph.TextCase = OfficeTextCase.Lowercase;
        paragraph.AddRun("Ο").Bold = true;
        paragraph.AddRun("Σ").Italic = true;

        using WordDocument word = odt.ToWord();
        WordParagraphInfo converted = Assert.Single(word.Inspect().Sections
            .SelectMany(section => section.Elements).OfType<WordParagraphInfo>());

        Assert.Equal("ος", converted.Text);
        Assert.Equal(new[] { "ο", "ς" }, converted.Runs.Select(run => run.Text).ToArray());
        Assert.True(converted.Runs[0].Bold);
        Assert.True(converted.Runs[1].Italic);
    }

    [Fact]
    public void OdtDisplayCaseUsesDocumentLanguageInsteadOfHostCulture() {
        CultureInfo originalCulture = CultureInfo.CurrentCulture;
        CultureInfo originalUiCulture = CultureInfo.CurrentUICulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("tr-TR");
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("tr-TR");
            OdtDocument odt = OdtDocument.Create();
            odt.Properties.Language = "en-US";
            OdtParagraph lowercase = odt.AddParagraph("I");
            lowercase.TextCase = OfficeTextCase.Lowercase;
            OdtParagraph capitalize = odt.AddParagraph("istanbul");
            capitalize.TextCase = OfficeTextCase.Capitalize;

            using WordDocument word = odt.ToWord();

            Assert.Equal(new[] { "i", "Istanbul" }, word.Paragraphs.Select(paragraph => paragraph.Text));
        } finally {
            CultureInfo.CurrentCulture = originalCulture;
            CultureInfo.CurrentUICulture = originalUiCulture;
        }
    }

    [Fact]
    public void OdpParagraphCapitalizePreservesWordContextAcrossFormattingBoundaries() {
        OdpDocument odp = OdpDocument.Create();
        OdpParagraph paragraph = odp.AddSlide("Text")
            .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Text")
            .AddParagraph();
        paragraph.TextCase = OfficeTextCase.Capitalize;
        paragraph.AddRun("he").Bold = true;
        paragraph.AddRun("llo world").Italic = true;

        using PowerPointDocument powerPoint = odp.ToPowerPoint();
        PowerPointParagraph converted = powerPoint.Slides.Single().TextBoxes.Single().Paragraphs.Single();

        Assert.Equal("Hello World", converted.Text);
        Assert.Equal(new[] { "He", "llo World" }, converted.Runs.Select(run => run.Text).ToArray());
        Assert.True(converted.Runs[0].Bold);
        Assert.True(converted.Runs[1].Italic);
    }

    [Fact]
    public void OdpParagraphLowercasePreservesFinalSigmaAcrossFormattingBoundaries() {
        OdpDocument odp = OdpDocument.Create();
        odp.Properties.Language = "el-GR";
        OdpParagraph paragraph = odp.AddSlide("Text")
            .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Text")
            .AddParagraph();
        paragraph.TextCase = OfficeTextCase.Lowercase;
        paragraph.AddRun("Ο").Bold = true;
        paragraph.AddRun("Σ").Italic = true;

        using PowerPointDocument powerPoint = odp.ToPowerPoint();
        PowerPointParagraph converted = powerPoint.Slides.Single().TextBoxes.Single().Paragraphs.Single();

        Assert.Equal("ος", converted.Text);
        Assert.Equal(new[] { "ο", "ς" }, converted.Runs.Select(run => run.Text).ToArray());
        Assert.True(converted.Runs[0].Bold);
        Assert.True(converted.Runs[1].Italic);
    }

    [Fact]
    public void OdpDisplayCaseUsesDocumentLanguageInsteadOfHostCulture() {
        CultureInfo originalCulture = CultureInfo.CurrentCulture;
        CultureInfo originalUiCulture = CultureInfo.CurrentUICulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("en-US");
            OdpDocument odp = OdpDocument.Create();
            odp.Properties.Language = "tr-TR";
            OdpTextBox textBox = odp.AddSlide("Text")
                .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Text");
            OdpParagraph capitalize = textBox.AddParagraph("istanbul");
            capitalize.TextCase = OfficeTextCase.Capitalize;
            OdpParagraph lowercase = textBox.AddParagraph("I");
            lowercase.TextCase = OfficeTextCase.Lowercase;

            using PowerPointDocument powerPoint = odp.ToPowerPoint();

            Assert.Equal(new[] { "İstanbul", "ı" },
                powerPoint.Slides.Single().TextBoxes.Single().Paragraphs.Select(paragraph => paragraph.Text));
        } finally {
            CultureInfo.CurrentCulture = originalCulture;
            CultureInfo.CurrentUICulture = originalUiCulture;
        }
    }

    [Fact]
    public void OdfCapitalizePreservesExistingWordCasingAcrossWordExcelAndPowerPointImports() {
        OdtDocument odt = OdtDocument.Create();
        OdtSpan odtSpan = odt.AddParagraph().AddRun("iPhone eBOOK");
        odtSpan.TextCase = OfficeTextCase.Capitalize;
        using WordDocument word = odt.ToWord();
        Assert.Equal("IPhone EBOOK", Assert.Single(word.Paragraphs).Text);

        OdsDocument ods = OdsDocument.Create();
        OdsCell odsCell = ods.AddSheet("Text").Cell(0, 0);
        odsCell.Text("iPhone eBOOK");
        odsCell.TextCase = OfficeTextCase.Capitalize;
        using ExcelDocument excel = ods.ToExcel();
        Assert.Equal("IPhone EBOOK", Assert.Single(excel.Inspect().Worksheets.Single().Cells).Value);

        OdpDocument odp = OdpDocument.Create();
        OdpRun odpRun = odp.AddSlide("Text")
            .AddTextBox(OdfTestGeometry.Cm(1, 1, 10, 3), null, "Text")
            .AddParagraph().AddRun("iPhone eBOOK");
        odpRun.TextCase = OfficeTextCase.Capitalize;
        using PowerPointDocument powerPoint = odp.ToPowerPoint();
        Assert.Equal("IPhone EBOOK", powerPoint.Slides.Single().TextBoxes.Single().Paragraphs.Single().Text);
    }

    [Fact]
    public void WordToOdtKeepsTextOfTrackedInsertions() {
        using WordDocument source = WordDocument.Create();
        WordParagraph paragraph = source.AddParagraph("Agreed ");
        source.TrackChanges = true;
        paragraph.AddText("later");

        Assert.Equal("Agreed later", Assert.Single(source.ToOdt().Paragraphs).Text);
    }
}
