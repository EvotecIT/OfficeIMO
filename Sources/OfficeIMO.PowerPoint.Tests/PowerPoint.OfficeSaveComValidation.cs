using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

[CollectionDefinition(OfficeSaveComRoundTrip.CollectionName, DisableParallelization = true)]
public sealed class PowerPointOfficeSaveComCollection {
}

/// <summary>
/// Opens OfficeIMO presentations in desktop PowerPoint without repair, saves them through PowerPoint and reloads
/// PowerPoint's copy. Set OFFICEIMO_RUN_OFFICE_SAVE_COM_VALIDATION=1 to run; OFFICEIMO_OFFICE_SAVE_COM_OUTPUT
/// overrides the output folder.
/// </summary>
[Collection(OfficeSaveComRoundTrip.CollectionName)]
public sealed class PowerPointOfficeSaveComValidationTests {
    private static readonly OfficeColor Brand = OfficeColor.Parse("1F4E79");

    [OfficeSaveComFact]
    [Trait("Category", "MicrosoftOfficeInteroperability")]
    public void OfficeImoPresentations_OpenWithoutRepairAndSaveInDesktopPowerPoint() {
        string directory = OfficeSaveComRoundTrip.ResolveOutputDirectory("PowerPoint");
        var cases = new List<OfficeSaveComCase> {
            Case("layouts-text", CreateLayoutsAndText(OfficeSaveComRoundTrip.FreshPath(directory, "layouts-text.pptx"))),
            Case("tables", CreateTables(OfficeSaveComRoundTrip.FreshPath(directory, "tables.pptx"))),
            Case("shapes-images", CreateShapesAndImages(OfficeSaveComRoundTrip.FreshPath(directory, "shapes-images.pptx"))),
            Case("charts", CreateCharts(OfficeSaveComRoundTrip.FreshPath(directory, "charts.pptx"))),
            Case("notes-sections-transitions", CreateNotesSectionsTransitions(OfficeSaveComRoundTrip.FreshPath(directory, "notes-sections-transitions.pptx"))),
            Case("theme-backgrounds-links", CreateThemeBackgroundsAndLinks(OfficeSaveComRoundTrip.FreshPath(directory, "theme-backgrounds-links.pptx"))),
            Case("composed-deck", CreateComposedDeck(OfficeSaveComRoundTrip.FreshPath(directory, "composed-deck.pptx"))),
            Case("load-edit-save", CreateLoadEditSave(directory)),
            CreateDamagedCalibration(directory)
        };

        IReadOnlyList<OfficeSaveComResult> results = OfficeSaveComRoundTrip.RunPowerPoint(cases, SlideCount);
        string summary = OfficeSaveComRoundTrip.WriteSummary(directory, "PowerPoint", results);
        OfficeSaveComRoundTrip.DeleteDocuments(results);
        OfficeSaveComRoundTrip.AssertResults(results, summary);
    }

    private static OfficeSaveComCase Case(string name, string path) => new(name, path, SlideCount(path));

    private static int SlideCount(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Load(path,
            new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        return presentation.Slides.Count;
    }

    private static PowerPointTextBox Placeholder(PowerPointSlide slide, PowerPointPlaceholderType type, string text) {
        PowerPointTextBox box = slide.AddTextBox(text);
        box.BindToPlaceholder(type);
        return box;
    }

    private static string ImagePath(string name) => Path.Combine(AppContext.BaseDirectory, "Images", name);

    private static string CreateLayoutsAndText(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        PowerPointSlide title = presentation.AddSlide(PowerPointSlideLayoutType.Title);
        Placeholder(title, PowerPointPlaceholderType.CenteredTitle, "Quarterly review");
        Placeholder(title, PowerPointPlaceholderType.SubTitle, "Generated with OfficeIMO");

        PowerPointSlide content = presentation.AddSlide(PowerPointSlideLayoutType.Text);
        Placeholder(content, PowerPointPlaceholderType.Title, "Agenda");
        PowerPointTextBox body = Placeholder(content, PowerPointPlaceholderType.Body, string.Empty);
        body.Clear();
        body.AddList(new[] { "Results", "Risks", "Next steps" });

        PowerPointSlide formatted = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        formatted.AddTitle("Text formatting", OfficeLength.Points(40), OfficeLength.Points(30), OfficeLength.Points(600), OfficeLength.Points(50));
        PowerPointTextBox text = formatted.AddTextBox(string.Empty, OfficeLength.Points(40), OfficeLength.Points(100), OfficeLength.Points(600), OfficeLength.Points(300));
        text.TextMargins(OfficeLength.Points(6), OfficeLength.Points(4), OfficeLength.Points(6), OfficeLength.Points(4));
        text.TextAutoFit = PowerPointTextAutoFit.Normal;
        PowerPointParagraph line = text.AddParagraph();
        line.AddText("Mix ");
        PowerPointTextRun bold = line.AddText("bold");
        bold.Bold = true;
        bold.Color = OfficeColor.Parse("C00000");
        line.AddText(", ");
        PowerPointTextRun italic = line.AddText("italic");
        italic.Italic = true;
        italic.Color = OfficeColor.Parse("0070C0");
        line.AddText(" and ");
        line.AddText("underlined").UnderlineStyle = OfficeTextDecorationStyle.Single;
        PowerPointParagraph variants = text.AddParagraph();
        PowerPointTextRun decorated = variants.AddText("double strike");
        decorated.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        variants.AddText(" H");
        variants.AddText("2").Subscript();
        variants.AddText("O x");
        variants.AddText("2").Superscript();
        PowerPointTextRun caps = variants.AddText(" small caps");
        caps.Capitalization = OfficeCapitalization.SmallCaps;
        text.AddBullet("First bullet");
        text.AddBullet("Second bullet");
        text.AddNumberedItem("First step");
        text.AddNumberedItem("Second step");
        text.ApplyAutoSpacing(lineSpacing: OfficeLineSpacing.Multiple(1.15), spacingAfter: OfficeLength.Points(2));
        PowerPointTextBox callout = formatted.AddTextBox("Centered callout", OfficeLength.Points(660), OfficeLength.Points(100), OfficeLength.Points(240), OfficeLength.Points(120));
        callout.FillColor = OfficeColor.Parse("E7F7FF");
        callout.StrokeColor = Brand;
        callout.TextVerticalAlignment = OfficeTextVerticalAlignment.Center;
        callout.ApplyTextStyle(PowerPointTextStyle.Body.WithColor(Brand));

        PowerPointSlide twoColumn = presentation.AddSlide(PowerPointSlideLayoutType.TwoColumnText);
        Placeholder(twoColumn, PowerPointPlaceholderType.Title, "Two columns");
        presentation.Save();
        return path;
    }

    private static string CreateTables(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
        Placeholder(slide, PowerPointPlaceholderType.Title, "Sales");
        PowerPointTable table = slide.AddTable(4, 4, new PowerPointTableOptions { Left = OfficeLength.Points(40), Top = OfficeLength.Points(120), Width = OfficeLength.Points(600), Height = OfficeLength.Points(200) });
        string[] header = { "Product", "Q1", "Q2", "Q3" };
        for (int column = 0; column < header.Length; column++) {
            PowerPointTableCell cell = table.GetCell(0, column);
            cell.Text = header[column];
            cell.Bold = true;
            cell.HorizontalAlignment = OfficeAlignment.Center;
        }
        for (int row = 1; row < 4; row++) {
            table.GetCell(row, 0).Text = "Product " + row;
            for (int column = 1; column < 4; column++) {
                PowerPointTableCell cell = table.GetCell(row, column);
                cell.Text = (row * column * 10).ToString(System.Globalization.CultureInfo.InvariantCulture);
                cell.FontSize = OfficeLength.Points(12);
                cell.VerticalAlignment = OfficeTextVerticalAlignment.Center;
                cell.PaddingLeft = OfficeLength.Points(4);
            }
        }
        PowerPointTableStyleInfo? style = presentation.TableStyles.FirstOrDefault(info => info.Name == "Medium Style 2 - Accent 1");
        table.ApplyStyle(new PowerPointTableStylePreset(styleId: style?.StyleId, firstRow: true, bandedRows: true));
        table.ColumnWidths(OfficeLength.Points(240), OfficeLength.Points(120), OfficeLength.Points(120), OfficeLength.Points(120));
        table.RowHeight(0, OfficeLength.Points(30));

        PowerPointSlide merged = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTable mergeTable = merged.AddTable(3, 3, new PowerPointTableOptions { Left = OfficeLength.Points(40), Top = OfficeLength.Points(60), Width = OfficeLength.Points(500), Height = OfficeLength.Points(150) });
        mergeTable.GetCell(0, 0).Text = "Merged header";
        mergeTable.MergeCells(0, 0, 0, 2);
        mergeTable.GetCell(1, 0).Text = "Tall";
        mergeTable.MergeCells(1, 0, 2, 0);
        mergeTable.GetCell(1, 1).FillColor = OfficeColor.Parse("FFF2CC");
        mergeTable.GetCell(1, 1).Text = "Filled";
        presentation.Save();
        return path;
    }

    private static string CreateShapesAndImages(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointAutoShape card = slide.AddRectangle(OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(260), OfficeLength.Points(140), "Card")
            .Fill(OfficeColor.Parse("E7F7FF"))
            .Stroke(OfficeColor.Parse("007ACC"), OfficeLength.Points(2));
        card.Rotation = -2;
        PowerPointAutoShape badge = slide.AddEllipse(OfficeLength.Points(320), OfficeLength.Points(40), OfficeLength.Points(80), OfficeLength.Points(80), "Badge")
            .Fill(OfficeColor.Parse("FDEBD0"));
        PowerPointAutoShape arrow = slide.AddShape(OfficePresetShapeType.RightArrow, OfficeLength.Points(420), OfficeLength.Points(60),
            OfficeLength.Points(160), OfficeLength.Points(60), "Arrow").Fill(OfficeColor.Parse("D9EAD3"));
        slide.AddLine(OfficeLength.Points(40), OfficeLength.Points(220), OfficeLength.Points(600), OfficeLength.Points(220));
        PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] { badge, arrow }, "Badge and arrow");
        Assert.NotNull(group);
        slide.AddImage(ImagePath("Kulek.jpg"), OfficeLength.Points(40), OfficeLength.Points(250), OfficeLength.Points(200), OfficeLength.Points(150));
        slide.AddImage(ImagePath("EvotecLogo.png"), OfficeLength.Points(300), OfficeLength.Points(250), OfficeLength.Points(150), OfficeLength.Points(60));

        PowerPointSlide flow = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
        Placeholder(flow, PowerPointPlaceholderType.Title, "Approval flow");
        PowerPointTextBox draft = flow.AddTextShape(OfficePresetShapeType.RoundRectangle, "Draft",
            OfficeLength.Points(60), OfficeLength.Points(170), OfficeLength.Points(140), OfficeLength.Points(60));
        PowerPointTextBox review = flow.AddTextShape(OfficePresetShapeType.FlowChartDecision, "Review",
            OfficeLength.Points(300), OfficeLength.Points(160), OfficeLength.Points(140), OfficeLength.Points(80));
        PowerPointTextBox publish = flow.AddTextShape(OfficePresetShapeType.Ellipse, "Publish",
            OfficeLength.Points(540), OfficeLength.Points(300), OfficeLength.Points(140), OfficeLength.Points(70));
        flow.AddConnector(draft, review, new PowerPointConnectorOptions { EndArrow = OfficeLineMarkerKind.Triangle });
        PowerPointConnector approved = flow.AddConnector(review, publish, new PowerPointConnectorOptions { StartSite = 3, EndSite = 0, Kind = OfficeConnectorKind.Elbow });
        approved.StrokeColor = Brand;
        approved.StrokeWidth = OfficeLength.Points(2);
        flow.AddConnector(publish, draft, new PowerPointConnectorOptions { StartSite = 2, EndSite = 2, Kind = OfficeConnectorKind.Curved }).StrokeDashStyle = OfficeStrokeDashStyle.Dash;

        PowerPointSlideMaster master = presentation.SlideMasters[0];
        PowerPointSlideLayout layout = master.AddLayout("Picture and content");
        OfficeLength width = presentation.SlideSize.Width;
        layout.AddPlaceholder(PowerPointPlaceholderType.Title, new OfficeRect(
            OfficeLength.Points(40), OfficeLength.Points(30), width - OfficeLength.Points(80), OfficeLength.Points(50)));
        layout.AddPlaceholder(PowerPointPlaceholderType.Picture, new OfficeRect(
            OfficeLength.Points(40), OfficeLength.Points(100), OfficeLength.Points(260), OfficeLength.Points(300)));
        PowerPointSlide custom = presentation.AddSlide(layout);
        custom.AddTextBox("Custom layout").BindToPlaceholder(PowerPointPlaceholderType.Title);
        custom.AddImage(ImagePath("Kulek.jpg")).BindToPlaceholder(PowerPointPlaceholderType.Picture);
        presentation.Save();
        return path;
    }

    private static string CreateCharts(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        string[] quarters = { "Q1", "Q2", "Q3", "Q4" };
        var data = new OfficeChartData(quarters, new[] {
            new OfficeSeries("Revenue", new[] { 10d, 14d, 19d, 23d }),
            new OfficeSeries("Cost", new[] { 8d, 9d, 12d, 13d })
        });
        var options = new PowerPointChartOptions {
            Left = OfficeLength.Points(40), Top = OfficeLength.Points(80),
            Width = OfficeLength.Points(560), Height = OfficeLength.Points(340)
        };
        foreach (OfficeChartType type in new[] { OfficeChartType.ColumnClustered, OfficeChartType.Line, OfficeChartType.Doughnut,
                     OfficeChartType.BarClustered, OfficeChartType.Area }) {
            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
            Placeholder(slide, PowerPointPlaceholderType.Title, type + " chart");
            slide.AddChart(type, data, options);
        }

        presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart(OfficeChartType.Pie,
            new OfficeChartData(quarters, new[] { new OfficeSeries("Share", new[] { 40d, 25d, 20d, 15d }) }), options);

        var combo = new OfficeChartData(quarters, new[] {
            new OfficeSeries("Adoption", new[] { 28D, 43D, 61D, 72D }) {
                ShowMarkers = false,
                ChartType = OfficeChartType.ColumnClustered
            },
            new OfficeSeries("Conversion", new[] { 6.2D, 7.8D, 9.6D, 11.4D }) {
                ShowMarkers = true,
                MarkerSize = OfficeLength.Points(8),
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddChart(OfficeChartType.ColumnClustered, combo, options);
        presentation.Save();
        return path;
    }

    private static string CreateNotesSectionsTransitions(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        PowerPointSlideTransition[] transitions = {
            PowerPointSlideTransition.Fade, PowerPointSlideTransition.Wipe, PowerPointSlideTransition.PushLeft,
            PowerPointSlideTransition.Prism, PowerPointSlideTransition.Morph, PowerPointSlideTransition.Cut
        };
        for (int index = 0; index < transitions.Length; index++) {
            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
            Placeholder(slide, PowerPointPlaceholderType.Title, transitions[index] + " transition");
            slide.AddRectangle(OfficeLength.Points(60 + index * 40), OfficeLength.Points(160), OfficeLength.Points(200), OfficeLength.Points(120), "Panel")
                .Fill(OfficeColor.Parse("E7F7FF"));
            slide.Transition = transitions[index];
            slide.Notes.Text = "Speaker notes for slide " + (index + 1) + ".\nSecond line of notes.";
        }
        presentation.AddSection("Introduction", startSlideIndex: 0);
        presentation.AddSection("Results", startSlideIndex: 2);
        presentation.AddSection("Closing", startSlideIndex: 4);
        presentation.Save();
        return path;
    }

    private static string CreateThemeBackgroundsAndLinks(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        presentation.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("C00000"));
        presentation.ThemeColor(OfficeColorRole.Accent2, OfficeColor.Parse("1F4E79"));
        presentation.ThemeLatinFonts("Cambria", "Calibri");

        PowerPointSlide solid = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        solid.BackgroundColor = OfficeColor.Parse("F7F7F7");
        PowerPointTextBox links = solid.AddTextBox(string.Empty, OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(600), OfficeLength.Points(200));
        PowerPointParagraph web = links.AddParagraph();
        web.AddText("Visit ");
        web.AddText("the OfficeIMO website").Hyperlink("https://officeimo.net/");
        PowerPointParagraph mail = links.AddParagraph();
        mail.AddText("Mail ").Hyperlink("mailto:info@example.com");

        PowerPointSlide gradient = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        gradient.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45D);
        PowerPointTextBox back = gradient.AddTextBox(string.Empty, OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(400), OfficeLength.Points(60));
        back.AddParagraph().AddText("Back to the first slide").Hyperlink(presentation.Slides[0]);

        PowerPointSlide picture = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        picture.BackgroundImage(ImagePath("BackgroundImage.png"));
        picture.AddTextBox("Picture background", OfficeLength.Points(40), OfficeLength.Points(40), OfficeLength.Points(400), OfficeLength.Points(60));
        presentation.Save();
        return path;
    }

    private static string CreateComposedDeck(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Create(path);
        presentation.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
        var chartData = new OfficeChartData(new[] { "Q1", "Q2", "Q3", "Q4" }, new[] {
            new OfficeSeries("Adoption", new[] { 28D, 43D, 61D, 72D })
        });
        PowerPointDeckPlan plan = new PowerPointDeckPlan()
            .AddSection("Delivery review", "Editable slides composed from a plan")
            .AddExecutiveSummary("Executive summary", "A decision-ready opening",
                new PowerPointExecutiveSummaryContent(
                    new[] { new PowerPointMetric("14", "slides"), new PowerPointMetric("0", "repairs") },
                    new[] { new PowerPointCardContent("Decision", new[] { "Ship the release" }) },
                    "Composed decks use native PowerPoint shapes."))
            .AddChartStory("Adoption", "Native chart with narrative",
                new PowerPointChartStoryContent(OfficeChartType.ColumnClustered, chartData,
                    new[] { "Adoption improved every quarter." }) { Caption = "Quarterly adoption" })
            .AddProcess("Delivery path", "Steps continue across slides",
                Enumerable.Range(1, 6).Select(index => new PowerPointProcessStep("Phase " + index, "Evidence for phase " + index + ".")))
            .AddCardGrid("Signals", "Cards rendered as shapes",
                Enumerable.Range(1, 6).Select(index => new PowerPointCardContent("Signal " + index, new[] { "Owner assigned" })))
            .AddAppendixTable("Detail", "Rows continue without truncation",
                new PowerPointTableData(new[] { "Workstream", "Status" },
                    Enumerable.Range(1, 14).Select(index => (IEnumerable<string>)new[] { "Workstream " + index, index % 3 == 0 ? "At risk" : "On track" })))
            .AddClosing("Next decision", new PowerPointClosingContent("Thank you.", "Questions and next steps."));
        PowerPointDeckDesign design = PowerPointDesignBrief.FromBrand(OfficeColor.Parse("#0B7FAB"), "com-validation", "delivery review").CreateDesign(0);
        presentation.Compose(plan, PowerPointCompositionOptions.FromDesign(design));
        presentation.Save();
        return path;
    }

    private static string CreateLoadEditSave(string directory) {
        string edited = OfficeSaveComRoundTrip.FreshPath(directory, "load-edit-save.pptx");
        string original = CreateLayoutsAndText(OfficeSaveComRoundTrip.FreshPath(directory, "load-edit-source.pptx"));
        File.Copy(original, edited, overwrite: true);
        File.Delete(original);
        using (PowerPointDocument presentation = PowerPointDocument.Load(edited)) {
            PowerPointTextBox? title = presentation.Slides[1].GetPlaceholder(PowerPointPlaceholderType.Title);
            Assert.NotNull(title);
            title!.Text = "Edited agenda";
            PowerPointSlide added = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
            Placeholder(added, PowerPointPlaceholderType.Title, "Added after load");
            added.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" },
                new[] { new OfficeSeries("Values", new[] { 1d, 2d }) }), new PowerPointChartOptions {
                    Left = OfficeLength.Points(40), Top = OfficeLength.Points(100),
                    Width = OfficeLength.Points(400), Height = OfficeLength.Points(250)
                });
            added.AddTable(2, 2, new PowerPointTableOptions { Left = OfficeLength.Points(480), Top = OfficeLength.Points(100), Width = OfficeLength.Points(300), Height = OfficeLength.Points(80) })
                .GetCell(0, 0).Text = "Added table";
            added.Notes.Text = "Notes added while editing.";
            presentation.Slides[0].Transition = PowerPointSlideTransition.Fade;
            presentation.Save();
        }
        return edited;
    }

    /// <summary>
    /// A known-good presentation whose text box offset is not a number. PowerPoint tolerates unknown elements, so an
    /// invalid attribute value is used: PowerPoint refuses the file rather than opening it.
    /// </summary>
    private static OfficeSaveComCase CreateDamagedCalibration(string directory) {
        string path = OfficeSaveComRoundTrip.FreshPath(directory, "calibration-damaged.pptx");
        using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
            presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Calibration");
            presentation.Save();
        }

        PackageEntries.Rewrite(path, "ppt/slides/slide1.xml", xml => {
            const string offset = "<a:off x=\"";
            int start = xml.IndexOf(offset, StringComparison.Ordinal);
            Assert.True(start >= 0, "The calibration slide has no shape offset.");
            int end = xml.IndexOf('"', start + offset.Length);
            return xml.Substring(0, start + offset.Length) + "not-a-number" + xml.Substring(end);
        });
        return new OfficeSaveComCase("calibration-damaged", path, 1, calibration: true);
    }
}
