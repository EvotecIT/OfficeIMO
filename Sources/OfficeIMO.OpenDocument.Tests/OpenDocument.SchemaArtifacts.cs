using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OpenDocumentSchemaArtifactTests {
    private static readonly byte[] TinyPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

    [Fact]
    [Trait("Category", "OpenDocumentSchemaArtifact")]
    public void EmitsRepresentativeOdf14Artifacts() {
        string? requestedOutput = Environment.GetEnvironmentVariable("OFFICEIMO_ODF_SCHEMA_OUTPUT");
        bool keep = !string.IsNullOrWhiteSpace(requestedOutput);
        string output = keep ? Path.GetFullPath(requestedOutput!) : Path.Combine(Path.GetTempPath(), "OfficeIMO-ODF-Schema-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(output);
        try {
            {
                OdtDocument text = OdtDocument.Create();
                text.AddHeading("Schema proof", 1);
                OdtParagraph richText = text.AddParagraph("Native ODT ");
                richText.Alignment = OfficeAlignment.Center;
                richText.IndentStart = OfficeLength.Points(12);
                OdtSpan richSpan = richText.AddRun("with formatting");
                richSpan.Bold = true;
                richSpan.Underline = true;
                richSpan.BackgroundColor = OfficeColor.Parse("#FFF200");
                richText.AddText(" and ");
                richText.AddHyperlink("a link", "https://example.com").Italic = true;
                text.AddParagraph("Date: ").AddField(OdtFieldKind.Date, "September 25, 2026");
                OdtParagraph cited = text.AddParagraph("A cited result");
                cited.AddFootnote("Footnote schema proof.");
                cited.AddText(" and a closing note");
                cited.AddEndnote("Endnote schema proof.");
                text.AddList().AddItem("One");
                text.AddTable(2, 2, "Proof").Cell(0, 0).Text = "Value";
                text.PageLayout.Header.AddParagraph("OfficeIMO");
                text.AddTrackedParagraphInsertion("Tracked schema proof", "OfficeIMO", new DateTimeOffset(2026, 7, 10, 0, 0, 0, TimeSpan.Zero));
                text.AddParagraph("Embedded image").AddImage(TinyPng, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "pixel.png" });
                text.Save(Path.Combine(output, "schema-proof-1.4.odt"));
                text.Save(Path.Combine(output, "schema-proof-1.4.fodt"), new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
                text.Save(Path.Combine(output, "schema-proof-1.3.odt"), new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
                Assert.True(text.Validate().IsValid);
            }
            {
                OdsDocument spreadsheet = OdsDocument.Create();
                OdsSheet sheet = spreadsheet.AddSheet("Data");
                sheet.Cell(0, 0).Text("Value");
                OdsCell formula = sheet.Cell(1, 0);
                formula.Formula = "of:=SUM([.A1:.A1])";
                formula.Decimal(1m);
                formula.NumberFormatName = spreadsheet.AddNumberStyle("Amount", 2).Name;
                formula.AddAnnotation("Calculated value", "OfficeIMO");
                OdsValidation validation = spreadsheet.AddValidation("PositiveWholeNumber",
                    OdsValidationConditionSyntax.Create(OdsValidationValueKind.WholeNumber,
                        OdsValidationComparison.GreaterThan, "0"));
                validation.HelpMessage("Input", "Enter a positive whole number.");
                formula.ValidationName = validation.Name;
                OdfStyle highlight = spreadsheet.Styles.CreateNamed("PositiveValue", OdfStyleFamily.TableCell);
                highlight.BackgroundColor = OfficeColor.Parse("#D9EAD3");
                OdfStyle conditional = spreadsheet.Styles.CreateAutomatic(OdfStyleFamily.TableCell);
                conditional.AddConditionalMap("cell-content()>0", highlight.Name, "$'Data'.$A$2");
                conditional.Bold = true;
                conditional.TextAlign = "center";
                conditional.CellVerticalAlign = "middle";
                conditional.CellWrapOption = "wrap";
                conditional.BackgroundColor = OfficeColor.Parse("#FFFFFF");
                formula.StyleName = conditional.Name;
                spreadsheet.Save(Path.Combine(output, "schema-proof-1.4.ods"));
                spreadsheet.Save(Path.Combine(output, "schema-proof-1.4.fods"), new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
                spreadsheet.Save(Path.Combine(output, "schema-proof-1.3.ods"), new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
                Assert.True(spreadsheet.Validate().IsValid);
            }
            {
                OdsDocument chartDocument = OdsDocument.Create();
                OdsSheet data = chartDocument.AddSheet("ChartData");
                data.Cell(0, 0).Text("Month");
                data.Cell(0, 1).Text("Sales");
                data.Cell(1, 0).Text("Jan");
                data.Cell(1, 1).Number(10);
                data.Cell(2, 0).Text("Feb");
                data.Cell(2, 1).Number(20);
                data.AddChart(OfficeChartType.ColumnClustered, "ChartData.$A$2:.$A$3",
                    new[] { new OdsChartSeries("ChartData.$B$2:.$B$3", "ChartData.$B$1") },
                    4, 2, OdfTestGeometry.Cm(1, 1, 10, 6), "Sales");
                chartDocument.Save(Path.Combine(output, "schema-chart-1.4.ods"));
                chartDocument.Save(Path.Combine(output, "schema-chart-1.3.ods"),
                    new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
                Assert.True(chartDocument.Validate().IsValid);
            }
            {
                OdsDocument pivotDocument = OdsDocument.Create();
                OdsSheet data = pivotDocument.AddSheet("PivotData");
                data.Cell(0, 0).Text("Region");
                data.Cell(0, 1).Text("Sales");
                data.Cell(1, 0).Text("North");
                data.Cell(1, 1).Number(10);
                OdsDataPilotTable pivot = pivotDocument.AddDataPilotTable(
                    "SalesPivot", "PivotData.A1:PivotData.B2", "PivotData.D1:PivotData.E3");
                pivot.AddField("Region", "row");
                pivot.AddField("Sales", "data", "sum");
                pivotDocument.AddNamedRange("SalesValues", "PivotData.$B$2:.$B$2");
                pivotDocument.Save(Path.Combine(output, "schema-pivot-1.4.ods"));
                pivotDocument.Save(Path.Combine(output, "schema-pivot-1.3.ods"),
                    new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
                Assert.True(pivotDocument.Validate().IsValid);
            }
            {
                OdgDocument drawing = OdgDocument.Create();
                OdgPage page = drawing.AddPage("Drawing proof");
                OdgShape box = page.Shapes.AddRectangle(OdfTestGeometry.Cm(1, 1, 6, 3));
                box.Text = "Native ODG";
                box.FontSize = OfficeLength.Points(18);
                box.FillColor = OfficeColor.Parse("#D1E9FF");
                page.Shapes.AddGroup("Group").Children.AddEllipse(OdfTestGeometry.Cm(9, 1, 4, 3)).Text = "Grouped";
                page.Shapes.AddLine(OfficeLength.Centimeters(7), OfficeLength.Centimeters(2), OfficeLength.Centimeters(9), OfficeLength.Centimeters(2));
                var image = page.Shapes.AddImage(TinyPng, OdfTestGeometry.Cm(1, 5, 7, 3), new OdfImageOptions { FileName = "pixel.png" });
                image.AddParagraph("First caption").FontSize = OfficeLength.Points(12);
                image.AddParagraph("Second caption").FontSize = OfficeLength.Points(10);
                drawing.Save(Path.Combine(output, "schema-proof-1.4.odg"));
                drawing.Save(Path.Combine(output, "schema-proof-1.4.fodg"), new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
                drawing.Save(Path.Combine(output, "schema-proof-1.3.odg"), new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
                Assert.True(drawing.Validate().IsValid);
            }
            {
                OdpDocument presentation = OdpDocument.Create();
                OdpSlide slide = presentation.AddSlide("Schema proof");
                presentation.MasterPages[0].BackgroundColor = OfficeColor.Parse("#F8FBFF");
                presentation.Layouts[0].AddPlaceholder("title", OdfTestGeometry.Cm(1, 1, 12, 2));
                OdpTextBox title = slide.AddTextBox(OdfTestGeometry.Cm(1, 1, 12, 2));
                title.PresentationClass = "title";
                OdpParagraph presentationText = title.AddParagraph();
                presentationText.AddText("Native ODP ");
                OdpRun presentationRun = presentationText.AddRun("with formatting");
                presentationRun.Bold = true;
                presentationRun.Strikethrough = true;
                presentationRun.BackgroundColor = OfficeColor.Parse("#FFF200");
                presentationText.AddText(" and ");
                presentationText.AddHyperlink("a link", "https://example.com").Underline = true;
                OdpRectangle rectangle = slide.AddRectangle(OdfTestGeometry.Cm(1, 4, 4, 2));
                rectangle.FillColor = OfficeColor.Parse("#D1E9FF");
                slide.AddFadeInAnimation(rectangle, TimeSpan.FromSeconds(1));
                slide.AddTable(OdfTestGeometry.Cm(7, 4, 8, 3), 2, 2, "Proof").Cell(0, 0).Text = "Value";
                slide.GetOrCreateSpeakerNotes().AddParagraph("Speaker notes");
                slide.TransitionType = "automatic";
                slide.TransitionStyle = "fade-from-center";
                presentation.Save(Path.Combine(output, "schema-proof-1.4.odp"));
                presentation.Save(Path.Combine(output, "schema-proof-1.4.fodp"), new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
                presentation.Save(Path.Combine(output, "schema-proof-1.3.odp"), new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });
                Assert.True(presentation.Validate().IsValid);
            }
        } finally {
            if (!keep && Directory.Exists(output)) Directory.Delete(output, recursive: true);
        }
    }

    [Fact]
    [Trait("Category", "OpenDocumentLibreOfficeArtifact")]
    public void ReopensLibreOfficeResavedArtifactsWithExpectedSemantics() {
        string? requestedInput = Environment.GetEnvironmentVariable("OFFICEIMO_ODF_INTEROP_INPUT");
        if (string.IsNullOrWhiteSpace(requestedInput)) return;
        string input = Path.GetFullPath(requestedInput!);
        string[] files = Directory.GetFiles(input, "*.*", SearchOption.AllDirectories)
            .Where(path => path.EndsWith(".odt", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".ods", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".odp", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".odg", StringComparison.OrdinalIgnoreCase)).ToArray();
        Assert.Equal(12, files.Length);

        foreach (string path in files) {
            OdfDocument document = OdfDocument.Load(path);
            OdfValidationResult validation = document.Validate();
            Assert.True(validation.IsValid, string.Join(Environment.NewLine, validation.Diagnostics.Select(item => item.Id + ": " + item.Message)));
            if (document is OdtDocument text) {
                Assert.Contains(text.ContentBlocks, block => block.Paragraph?.Text.IndexOf("Schema proof", StringComparison.Ordinal) >= 0);
                OdtParagraph rich = text.Paragraphs.Single(paragraph => paragraph.Text.IndexOf("Native ODT", StringComparison.Ordinal) >= 0);
                Assert.Contains(rich.InlineNodes, node => node.Kind == OdtInlineNodeKind.Span && node.Span!.Underline == true);
                Assert.Contains(rich.InlineNodes, node => node.Kind == OdtInlineNodeKind.Hyperlink &&
                    Uri.Compare(new Uri(node.Hyperlink!.Href), new Uri("https://example.com"),
                        UriComponents.AbsoluteUri, UriFormat.SafeUnescaped, StringComparison.OrdinalIgnoreCase) == 0);
                OdtParagraph cited = text.Paragraphs.Single(paragraph => paragraph.Text.StartsWith("A cited result", StringComparison.Ordinal));
                Assert.Contains(cited.Notes, note => note.Kind == OdtNoteKind.Footnote &&
                    note.Paragraphs.Any(paragraph => paragraph.Text.IndexOf("Footnote schema proof", StringComparison.Ordinal) >= 0));
                Assert.Contains(cited.Notes, note => note.Kind == OdtNoteKind.Endnote &&
                    note.Paragraphs.Any(paragraph => paragraph.Text.IndexOf("Endnote schema proof", StringComparison.Ordinal) >= 0));
            } else if (document is OdgDocument drawing) {
                OdgPage page = Assert.Single(drawing.Pages);
                Assert.Equal("Native ODG", page.Shapes[0].Text);
                Assert.Equal("Grouped", page.Shapes[1].Children[0].Text);
                var image = page.Shapes[3];
                Assert.Equal(TinyPng, image.GetImageBytes());
                Assert.Equal(new[] { "First caption", "Second caption" }, image.Paragraphs.Select(p => p.Text));
            } else if (document is OdsDocument spreadsheet) {
                if (Path.GetFileName(path).StartsWith("schema-chart", StringComparison.Ordinal)) {
                    OdsChart chart = Assert.Single(spreadsheet.GetSheet("ChartData")!.Charts);
                    Assert.Equal("chart:bar", chart.ChartClass);
                    Assert.Equal("Sales", chart.Title);
                    continue;
                }
                if (Path.GetFileName(path).StartsWith("schema-pivot", StringComparison.Ordinal)) {
                    OdsDataPilotTable pivot = Assert.Single(spreadsheet.DataPilotTables);
                    Assert.Equal("SalesPivot", pivot.Name);
                    Assert.Contains(pivot.Fields, item => item.SourceFieldName == "Sales" && item.Function == "sum");
                    continue;
                }
                OdsSheet sheet = spreadsheet.GetSheet("Data")!;
                Assert.Equal("Value", sheet.GetValue(0, 0).DisplayText);
                OdsCell formula = sheet.Cell(1, 0);
                Assert.Contains(formula.Annotations, annotation => annotation.Text == "Calculated value" && annotation.Creator == "OfficeIMO");
                Assert.False(string.IsNullOrWhiteSpace(formula.ValidationName));
                Assert.Equal(OfficeAlignment.Center, formula.Alignment);
                Assert.Equal(OfficeTextVerticalAlignment.Center, formula.VerticalAlignment);
                Assert.Equal("wrap", formula.WrapOption);
                Assert.Contains(spreadsheet.Validations, item => item.ParsedCondition?.ValueKind == OdsValidationValueKind.WholeNumber);
                OdfStyle? conditional = spreadsheet.Styles.Find(OdfStyleFamily.TableCell, formula.StyleName!);
                Assert.Contains(conditional!.ConditionalMaps, map =>
                    map.Condition.EndsWith("cell-content()>0", StringComparison.Ordinal) &&
                    spreadsheet.Styles.Named.Any(style => style.Family == OdfStyleFamily.TableCell &&
                        style.Name == map.ApplyStyleName));
            } else if (document is OdpDocument presentation) {
                OdpParagraph rich = presentation.Slides.SelectMany(slide => slide.Shapes).OfType<OdpTextBox>()
                    .SelectMany(box => box.Paragraphs).Single(paragraph => paragraph.Text.IndexOf("Native ODP", StringComparison.Ordinal) >= 0);
                Assert.Contains(rich.InlineNodes, node => node.Kind == OdpInlineNodeKind.Run && node.Run!.Strikethrough == true);
                Assert.Contains(rich.InlineNodes, node => node.Kind == OdpInlineNodeKind.Hyperlink &&
                    Uri.Compare(new Uri(node.Hyperlink!.Href), new Uri("https://example.com"),
                        UriComponents.AbsoluteUri, UriFormat.SafeUnescaped, StringComparison.OrdinalIgnoreCase) == 0);
            }
        }
    }
}
