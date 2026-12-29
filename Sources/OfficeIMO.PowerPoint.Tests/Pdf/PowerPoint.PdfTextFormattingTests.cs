using System.Text;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointPdfTextFormattingTests {
    [Fact]
    public void TableParagraphMarkIgnoresTextInsideRunExtensions() {
        const int drawing = OfficeXmlNamespaces.DrawingML;
        using var source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide();
        PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = OfficeLength.Points(10), Top = OfficeLength.Points(10), Width = OfficeLength.Points(200), Height = OfficeLength.Points(60) });
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = string.Empty;
        var paragraph = Assert.Single(cell.Paragraphs).Element;
        var mark = paragraph.Child(drawing, "endParaRPr");
        if (mark.IsNone) mark = paragraph.Append(paragraph.CreateElement(drawing, "endParaRPr"));
        mark.SetInt32Attribute("sz", 2200);
        var runProperties = paragraph.Child(drawing, "r").GetOrPrependChild(drawing, "rPr");
        runProperties.SetInt32Attribute("sz", 1300);
        var extensions = runProperties.Append(runProperties.CreateElement(drawing, "extLst"));
        var extension = extensions.Append(extensions.CreateElement(drawing, "ext"));
        extension.SetAttribute("uri", "urn:officeimo:test:table-text-decoy");
        extension.Append(extension.CreateElement(drawing, "t")).SetInnerText("Extension text");
        slide.PartRef.MarkEdited();

        using var saved = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));
        using PdfCore.PdfDocument pdf = saved.ConvertToPdfWithEvidence().Value;
        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(pdf.Blocks));
        var item = Assert.Single(canvas.Items.OfType<PdfCore.PdfCanvasTableItem>());
        PdfCore.PdfTextRun run = Assert.Single(Assert.Single(item.Block.Cells).Single().Runs);

        Assert.Empty(run.Text);
        Assert.Equal(22D, run.FontSize?.ToPoints());
    }

    [Fact]
    public void ShapeAndRunSlideLinksResolveToTheExportedPdfPage() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide first = presentation.AddSlide();
        presentation.AddSlide();
        PowerPointTextBox box = first.AddTextBox("Linked",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        box.Hyperlink = new Uri("#slide-2", UriKind.Relative);
        box.Paragraphs[0].Runs[0].Hyperlink = new Uri("#slide-2", UriKind.Relative);
        PdfCore.PdfDocumentConversionResult conversion = presentation.ConvertToPdfWithEvidence();
        PdfCore.PdfDocumentInfo pdf = PdfCore.PdfInspector.Inspect(conversion.ToBytes());
        Assert.Equal(2, Assert.Single(pdf.NamedDestinations, d => d.Name == "powerpoint-slide-2").PageNumber);
        Assert.Equal(2, pdf.LinkAnnotations.Count);
        Assert.All(pdf.LinkAnnotations, link => Assert.Equal("powerpoint-slide-2", link.DestinationName));
        Assert.Contains(pdf.LinkAnnotations, link => link.X2 - link.X1 < PowerPointUnits.ToPoints(box.Width.ToEmus()));
        Assert.DoesNotContain(conversion.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void EmptyRunsDoNotReportCharacterSpacingLoss(bool visibleText, bool table) {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        string text = visibleText ? "Visible" : string.Empty;
        PowerPointParagraph paragraph;
        if (table) {
            PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(10), Top = global::OfficeIMO.OfficeLength.Points(10), Width = global::OfficeIMO.OfficeLength.Points(200), Height = global::OfficeIMO.OfficeLength.Points(40) }).GetCell(0, 0);
            cell.Text = text;
            paragraph = cell.Paragraphs[0];
        } else {
            paragraph = slide.AddTextBox(text,global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40)).Paragraphs[0];
        }
        paragraph.AddText(string.Empty).CharacterSpacing = global::OfficeIMO.OfficeLength.Points(1.25);
        var conversion = presentation.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "character-spacing-approximation");
        Assert.DoesNotContain(conversion.Report.Diagnostics,
            diagnostic => diagnostic.Code == "powerpoint-character-spacing-approximated");
    }

    [Fact]
    public void FieldOnlyTextInheritsTrackingAndHonorsAZeroReset() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextBox box = presentation.AddSlide().AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        PowerPointParagraph paragraph = box.Paragraphs[0];
        paragraph.EditFixtureParagraph(markup => markup.RemoveAllChildren<A.Run>());
        paragraph.AddField("slidenum", "1", "{33333333-3333-3333-3333-333333333333}");
        paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(new A.DefaultRunProperties { Spacing = 125 }));
        Assert.Contains(presentation.ConvertToPdfWithEvidence().Report.Diagnostics,
            diagnostic => diagnostic.Code == "powerpoint-character-spacing-approximated");
        paragraph.InlineNodes.Single().Run!.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(0);
        Assert.DoesNotContain(presentation.ConvertToPdfWithEvidence().Report.Diagnostics,
            diagnostic => diagnostic.Code == "powerpoint-character-spacing-approximated");
    }

    [Fact]
    public void NativeAppleLayoutTrackingIsReportedAndExplicitZeroClearsInheritance() {
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "IWorkCorpus", "native-exports", "keynote-image-tracking-v15.4.pptx");
        using PowerPointDocument presentation = PowerPointDocument.Load(path);
        PowerPointTextBox title = presentation.Slides[0].TextBoxes.First(box => box.Paragraphs.Any(item => item.InlineNodes.Any(node => node.Run != null)));
        PowerPointParagraph paragraph = title.Paragraphs.First(item => item.InlineNodes.Any(node => node.Run != null));
        PowerPointTextRun run = paragraph.InlineNodes.First(node => node.Run != null).Run!;
        Assert.Null(run.CharacterSpacing?.ToPoints());
        Assert.Equal(-2.32, PowerPointEffectiveRunStyleResolver.ResolveCharacterSpacingPoints(run, paragraph, title));
        Assert.Contains(presentation.ConvertToPdfWithEvidence().Report.Diagnostics,
            diagnostic => diagnostic.Code == "powerpoint-character-spacing-approximated"
                && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        foreach (PowerPointTextRun authored in title.Paragraphs.SelectMany(item => item.InlineNodes).Where(node => node.Run != null).Select(node => node.Run!)) authored.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(0);
        Assert.Equal(0, PowerPointEffectiveRunStyleResolver.ResolveCharacterSpacingPoints(run, paragraph, title));
    }

    [Theory]
    [InlineData("paragraph")]
    [InlineData("list")]
    [InlineData("master")]
    public void InheritedTrackingParticipatesInRenderingEvidence(string owner) {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextBox box = presentation.AddSlide().AddTextBox("Inherited",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40));
        A.DefaultRunProperties defaults = new() { Spacing = 125 };
        if (owner == "paragraph") box.Paragraphs[0].SetFixtureParagraphProperties(new A.ParagraphProperties(defaults));
        else if (owner == "list") box.AppendFixtureTextStyle(new A.Level1ParagraphProperties(defaults));
        else {
            EditMasterTextDefaults(box.OwnerSlide!, master => master.Spacing = 125);
        }
        Assert.Contains(presentation.ConvertToPdfWithEvidence().Report.Diagnostics,
            diagnostic => diagnostic.Code == "powerpoint-character-spacing-approximated");
        box.Paragraphs[0].Runs[0].CharacterSpacing = global::OfficeIMO.OfficeLength.Points(0);
        Assert.DoesNotContain(presentation.ConvertToPdfWithEvidence().Report.Diagnostics,
            diagnostic => diagnostic.Code == "powerpoint-character-spacing-approximated");
    }

    [Fact]
    public void CharacterSpacingSurvivesSaveReopenAndRenderingReportsItsApproximation() {
        using var bytes = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(bytes, new PowerPointCreateOptions())) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Spaced",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40)).Paragraphs[0].Runs[0].CharacterSpacing = global::OfficeIMO.OfficeLength.Points(-2.32);
            PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(10), Top = global::OfficeIMO.OfficeLength.Points(80), Width = global::OfficeIMO.OfficeLength.Points(200), Height = global::OfficeIMO.OfficeLength.Points(60) }).GetCell(0, 0);
            cell.Text = "Cell";
            cell.Paragraphs[0].Runs[0].CharacterSpacing = global::OfficeIMO.OfficeLength.Points(1.25);
            presentation.Save();
        }
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(bytes.ToArray()));
        Assert.Equal(-2.32, reopened.Slides[0].TextBoxes.Single().Paragraphs[0].Runs[0].CharacterSpacing?.ToPoints());
        Assert.Equal(1.25, reopened.Slides[0].Tables.Single().GetCell(0, 0).Paragraphs[0].Runs[0].CharacterSpacing?.ToPoints());
        PdfCore.PdfDocumentConversionResult conversion = reopened.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Report.Diagnostics, d => d.Code == OfficeDiagnosticCodes.PowerpointCharacterSpacingApproximated
            && d.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(conversion.Warnings, warning => warning.Code == "character-spacing-approximation");
    }

    [Theory]
    [InlineData("paragraph")]
    [InlineData("list")]
    [InlineData("master")]
    public void InheritedTableHighlightsUseTheConsumingSlideColorMap(string owner) {
        using var presentation = PowerPointDocument.Create();
        presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("FF0000"));
        presentation.ThemeColor(OfficeColorRole.Accent2, OfficeColor.Parse("112233"));
        var slide = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        var map = new A.OverrideColorMapping();
        var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
        var baseMap = new P.ColorMap(Encoding.UTF8.GetString(master.Root.Child(OfficeXmlNamespaces.PresentationML, "clrMap").OuterXml()));
        map.SetAttributes(baseMap.GetAttributes());
        map.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("accent1", string.Empty, "accent2"));
        PowerPointPackageFixture.SetSlideChild(slide, "clrMapOvr", new P.ColorMapOverride(map));
        var table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = OfficeLength.Points(10), Top = OfficeLength.Points(10), Width = OfficeLength.Points(200), Height = OfficeLength.Points(60) });
        var cell = table.GetCell(0, 0);
        cell.Text = "Mapped highlight";
        var run = cell.Runs[0];
        run.EditFixtureRunProperties(properties => {
            properties.RemoveAllChildren<A.SolidFill>();
            properties.AddChild(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
        });
        var highlight = new A.Highlight(new A.SchemeColor(new A.Alpha { Val = 50000 }) { Val = A.SchemeColorValues.Accent1 });
        var defaults = new A.DefaultRunProperties(highlight);
        if (owner == "paragraph") cell.Paragraphs[0].SetFixtureParagraphProperties(new A.ParagraphProperties(defaults));
        else if (owner == "list") cell.AppendFixtureTextStyle(new A.Level1ParagraphProperties(defaults));
        else {
            EditMasterTextDefaults(slide, existing => existing.Append(highlight.CloneNode(true)));
        }
        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        Assert.True(PowerPointSlideImageRenderer.TryCreateTableDrawing(reopened.Slides[0].Tables.Single(), allowGaps: false, out var drawing, out string? reason), reason);
        var drawn = Assert.Single(drawing.Elements.OfType<OfficeDrawingRichText>().SelectMany(item => item.Runs),
            item => item.Text == "Mapped highlight");
        Assert.Equal(OfficeColor.FromRgba(17, 34, 51, 128), drawn.BackgroundColor);
        Assert.Equal(OfficeColor.FromRgb(17, 34, 51), drawn.Color);
    }

    [Fact]
    public void NativeRunFormattingProjectsToSharedDrawingRuns() {
        using PowerPointDocument presentation = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextRun authored = presentation.AddSlide()
            .AddTextBox("Styled",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40))
            .Paragraphs[0].Runs[0];
        authored.Bold = true;
        authored.Italic = true;
        authored.UnderlineStyle = OfficeTextDecorationStyle.Wavy;
        authored.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        authored.Subscript();
        authored.Capitalization = OfficeCapitalization.SmallCaps;
        authored.Color = OfficeColor.Parse("336699");
        authored.FontFamily = "Aptos";
        authored.FontSize = global::OfficeIMO.OfficeLength.Points(14D);

        PdfCore.PdfDocumentConversionResult conversion = presentation.ConvertToPdfWithEvidence();
        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(conversion.Value.Blocks));
        OfficeRichTextRun run = Assert.Single(
            GetDrawingTextRuns(canvas),
            item => item.Text == "STYLED");

        Assert.Equal("STYLED", run.Text);
        Assert.True(run.Bold);
        Assert.True(run.Italic);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, run.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Subscript, run.Baseline);
        Assert.Equal(OfficeColor.FromRgb(51, 102, 153), run.Color);
        Assert.Equal("Aptos", run.FontFamily);
        Assert.Equal(14D, run.FontSize.ToPoints());
        Assert.Contains(conversion.Warnings, warning => warning.Code == "small-caps-approximation");
    }

    [Fact]
    public void NativeRunCapitalizationUsesTheRunLanguage() {
        using PowerPointDocument presentation = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextRun authored = presentation.AddSlide()
            .AddTextBox("i",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(40))
            .Paragraphs[0].Runs[0];
        authored.Capitalization = OfficeCapitalization.AllCaps;
        authored.Language = "tr-TR";

        PdfCore.PdfDocumentConversionResult conversion = presentation.ConvertToPdfWithEvidence();
        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(conversion.Value.Blocks));
        OfficeRichTextRun run = Assert.Single(
            GetDrawingTextRuns(canvas),
            item => item.Text == "İ");

        Assert.Equal("İ", run.Text);
    }

    [Fact]
    public void NoncanonicalBaselinePercentagesAreReportedForTextBoxesAndTables() {
        using PowerPointDocument presentation = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Text",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(40)).Paragraphs[0].Runs[0].BaselinePercent = 5D;
        PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(150), Top = global::OfficeIMO.OfficeLength.Points(10), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(40) }).GetCell(0, 0);
        cell.Text = "Cell";
        cell.Paragraphs[0].Runs[0].BaselinePercent = 80D;

        PdfCore.PdfDocumentConversionResult conversion = presentation.ConvertToPdfWithEvidence();

        Assert.Single(conversion.Warnings, warning => warning.Code == "baseline-percent-approximation");
    }

    [Theory]
    [InlineData("master", false)]
    [InlineData("master", true)]
    [InlineData("paragraph", true)]
    [InlineData("list", true)]
    public void TableRunFormattingResolvesParagraphListAndThemeDefaults(string colorSource, bool useTableStyle) {
        using PowerPointDocument presentation = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        presentation.ClearThemeTextDefaults();
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(10), Top = global::OfficeIMO.OfficeLength.Points(10), Width = global::OfficeIMO.OfficeLength.Points(200), Height = global::OfficeIMO.OfficeLength.Points(60) });
        table.StyleId = useTableStyle ? "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" : null;
        table.FirstRow = true;
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = "i";
        A.Paragraph paragraph = Assert.Single(cell.Paragraphs).ReadFixtureParagraph();
        paragraph.ParagraphProperties = new A.ParagraphProperties(
            new A.DefaultRunProperties {
                Bold = true,
                Underline = A.TextUnderlineValues.Wavy,
                Capital = A.TextCapsValues.All
            });
        cell.AppendFixtureTextStyle(new A.DefaultParagraphProperties(new A.DefaultRunProperties { Language = "tr-TR" }));
        var listDefaults = new A.DefaultRunProperties { Strike = A.TextStrikeValues.DoubleStrike, Baseline = 30000 };
        EditMasterTextDefaults(cell.Table.OwnerSlide!, themeDefaults => {
            themeDefaults.Italic = true;
            themeDefaults.FontSize = 1800;
            // Replace the inherited choices instead of adding duplicate font/fill elements.
            themeDefaults.RemoveAllChildren<A.LatinFont>();
            themeDefaults.RemoveAllChildren<A.SolidFill>();
            themeDefaults.Append(new A.LatinFont { Typeface = "+mn-lt" });
            themeDefaults.Append(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
        });
        if (colorSource == "paragraph") {
            paragraph.ParagraphProperties.GetFirstChild<A.DefaultRunProperties>()!.Append(
                new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
        } else if (colorSource == "list") {
            listDefaults.Append(
                    new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }));
        }
        cell.AppendFixtureTextStyle(new A.Level1ParagraphProperties(listDefaults));
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        PowerPointPartRef master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(cell.Table.OwnerSlide!));
        master.Root.Child(p, "clrMap").SetAttribute("accent1", "accent2");
        master.MarkEdited();
        PowerPointPartRef theme = master.RelatedPart(PowerPointPartRef.ThemeRelationshipType);
        OfficeXmlNode elements = theme.Root.Child(a, "themeElements");
        elements.Child(a, "fontScheme").Child(a, "minorFont").Child(a, "latin").SetAttribute("typeface", "Theme Minor");
        OfficeXmlNode accent = elements.Child(a, "clrScheme").Child(a, "accent2");
        while (accent.FirstChild.Exists) accent.FirstChild.Remove();
        accent.Append(PowerPointPackageFixture.ReadNode(new A.RgbColorModelHex { Val = "123456" }));
        theme.MarkEdited();
        Assert.Single(paragraph.Elements<A.Run>()).RunProperties = new A.RunProperties();
        A.EndParagraphRunProperties? end = paragraph.GetFirstChild<A.EndParagraphRunProperties>();
        var field = new A.Field(new A.RunProperties(), new A.Text("i")) {
            Id = "{11111111-1111-1111-1111-111111111111}",
            Type = "slidenum"
        };
        if (end != null) paragraph.InsertBefore(field, end);
        else paragraph.Append(field);
        cell.SetFixtureCellParagraphs(paragraph);

        PdfCore.PdfDocument document = presentation.ConvertToPdfWithEvidence().Value;
        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(document.Blocks));
        PdfCore.PdfTextRun[] runs = Assert.Single(
            Assert.Single(canvas.Items.OfType<PdfCore.PdfCanvasTableItem>()).Block.Cells).Single().Runs.ToArray();

        Assert.Equal(new[] { "İ", "İ" }, runs.Select(run => run.Text));
        Assert.All(runs, run => {
            Assert.True(run.Bold);
            Assert.True(run.Italic);
            Assert.Equal(OfficeTextDecorationStyle.Wavy, run.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
            Assert.Equal(global::OfficeIMO.OfficeTextBaseline.Superscript, run.Baseline);
            Assert.Equal(18D, (run.FontSize?.ToPoints()));
            Assert.Equal("Theme Minor", run.FontFamily);
            // Local text formatting overrides table regions; the master is a
            // fallback when an active table region supplies no text color.
            Assert.Equal(useTableStyle && colorSource == "master" ? global::OfficeIMO.OfficeColor.White
                : global::OfficeIMO.OfficeColor.FromRgb(18, 52, 86), run.Color);
        });
    }

    [Fact]
    public void TextBoxRunsAndFieldsResolveParagraphListAndMasterDefaults() {
        using PowerPointDocument presentation = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTextBox textBox = presentation.AddSlide()
            .AddTextBox("i",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(60));
        PowerPointParagraph paragraph = Assert.Single(textBox.Paragraphs);
        paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(
            new A.DefaultRunProperties {
                Bold = true,
                Underline = A.TextUnderlineValues.Wavy,
                Capital = A.TextCapsValues.All
            }));
        textBox.AppendFixtureTextStyle(new A.DefaultParagraphProperties(
            new A.DefaultRunProperties { Language = "tr-TR" }));
        textBox.AppendFixtureTextStyle(new A.Level1ParagraphProperties(
            new A.DefaultRunProperties {
                Strike = A.TextStrikeValues.DoubleStrike,
                Baseline = 30000
            }));
        EditMasterTextDefaults(textBox.OwnerSlide!, masterDefaults => {
            masterDefaults.Italic = true;
            masterDefaults.FontSize = 1800;
            masterDefaults.RemoveAllChildren<A.LatinFont>();
            masterDefaults.Append(new A.LatinFont { Typeface = "Aptos" });
        });
        Assert.Single(paragraph.Runs).SetFixtureRunProperties(new A.RunProperties());
        textBox.Paragraphs[0].AddField("slidenum", "i", "{33333333-3333-3333-3333-333333333333}");

        PdfCore.PdfDocument document = presentation.ConvertToPdfWithEvidence().Value;
        var canvas = Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(document.Blocks));
        OfficeRichTextRun[] runs = GetDrawingTextRuns(canvas)
            .Where(run => run.Text == "İ")
            .ToArray();

        Assert.Equal(2, runs.Length);
        Assert.All(runs, run => {
            Assert.True(run.Bold);
            Assert.True(run.Italic);
            Assert.Equal(OfficeTextDecorationStyle.Wavy, run.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
            Assert.Equal(OfficeTextBaseline.Superscript, run.Baseline);
            Assert.Equal(18D, run.FontSize.ToPoints());
            Assert.Equal("Aptos", run.FontFamily);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TableInheritedAndFieldFontsParticipateInPdfFontPreflight(bool useTableStyle) {
        const string inheritedFamily = "OfficeIMO Missing Inherited Table Face";
        const string fieldFamily = "OfficeIMO Missing Field Face";
        using PowerPointDocument presentation = PowerPointDocument.Create(
            new MemoryStream(), new PowerPointCreateOptions());
        PowerPointTable table = presentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(10), Top = global::OfficeIMO.OfficeLength.Points(10), Width = global::OfficeIMO.OfficeLength.Points(200), Height = global::OfficeIMO.OfficeLength.Points(60) });
        if (!useTableStyle) table.StyleId = null;
        PowerPointTableCell cell = table.GetCell(0, 0);
        cell.Text = "Run";
        A.Paragraph paragraph = Assert.Single(cell.Paragraphs).ReadFixtureParagraph();
        EditMasterTextDefaults(cell.Table.OwnerSlide!, defaults => {
            defaults.RemoveAllChildren<A.LatinFont>();
            defaults.Append(new A.LatinFont { Typeface = inheritedFamily });
        });
        var field = new A.Field(
            new A.RunProperties(new A.LatinFont { Typeface = fieldFamily }),
            new A.Text("Field")) {
            Id = "{22222222-2222-2222-2222-222222222222}",
            Type = "slidenum"
        };
        A.EndParagraphRunProperties? end = paragraph.GetFirstChild<A.EndParagraphRunProperties>();
        if (end != null) paragraph.InsertBefore(field, end);
        else paragraph.Append(field);
        cell.SetFixtureCellParagraphs(paragraph);

        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(
            new PowerPointPdfExportOptions {
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
            });

        // A table font reference overrides the master fallback. Preflight must
        // report the inherited face only when it actually participates in text.
        Assert.Equal(!useTableStyle, result.Warnings.Any(warning => warning.Code == "font-family-substitution"
            && warning.Details.TryGetValue("fontFamily", out string? family) && family == inheritedFamily));
        Assert.Contains(result.Warnings, warning => warning.Code == "font-family-substitution"
            && warning.Details.TryGetValue("fontFamily", out string? family) && family == fieldFamily);
    }
    private static void EditMasterTextDefaults(PowerPointSlide slide, Action<A.DefaultRunProperties> edit) {
        const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
        PowerPointPartRef master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(slide));
        OfficeXmlNode style = master.Root.Child(p, "txStyles").Child(p, "otherStyle");
        OfficeXmlNode level = style.Child(a, "lvl1pPr");
        if (level.IsNone) level = style.Append(style.CreateElement(a, "lvl1pPr"));
        OfficeXmlNode previous = level.Child(a, "defRPr");
        A.DefaultRunProperties properties = previous.Exists
            ? new A.DefaultRunProperties(Encoding.UTF8.GetString(previous.OuterXml()))
            : new A.DefaultRunProperties();
        edit(properties);
        level.InsertBefore(PowerPointPackageFixture.ReadNode(properties), previous);
        previous.Remove();
        master.MarkEdited();
    }

    internal static System.Collections.Generic.IEnumerable<OfficeRichTextRun> GetDrawingTextRuns(PdfCore.PdfCanvasBlock canvas) {
        foreach (OfficeDrawingElement element in canvas.Items.OfType<PdfCore.PdfCanvasDrawingItem>().SelectMany(item => item.Block.Drawing.Elements)) {
            if (element is OfficeDrawingRichText rich) {
                foreach (OfficeRichTextRun run in rich.Runs) yield return run;
            } else if (element is OfficeDrawingText text) {
                yield return new OfficeRichTextRun(text.Text, OfficeLength.Points(text.Font.Size), text.Color ?? OfficeColor.Black,
                    text.Font.IsBold, text.Font.IsItalic, text.Font.IsUnderline, text.Font.FamilyName);
            }
        }
    }

}
