using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.GoogleWorkspace;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.GoogleSlides;
using System.Globalization;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public sealed partial class GoogleSlidesTests {
        [Fact]
        public async Task Exporter_NewDeckPlaceholderDeletionIsNotClassifiedAsCallerDataLoss() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("New deck content");
            var contexts = new List<GoogleWorkspaceOperationContext>();
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                string uri = request.RequestUri!.AbsoluteUri;
                if (request.Method == HttpMethod.Post && uri == "https://slides.googleapis.com/v1/presentations") {
                    return Task.FromResult(Json("{\"presentationId\":\"new-deck\"}"));
                }
                if (request.Method == HttpMethod.Get && uri == "https://slides.googleapis.com/v1/presentations/new-deck") {
                    return Task.FromResult(Json("{\"presentationId\":\"new-deck\",\"revisionId\":\"revision-1\",\"slides\":[{\"objectId\":\"initial-slide\"}]}"));
                }
                if (request.Method == HttpMethod.Post && uri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    return Task.FromResult(Json("{\"presentationId\":\"new-deck\",\"writeControl\":{\"requiredRevisionId\":\"revision-2\"}}"));
                }
                if (request.Method == HttpMethod.Get && request.RequestUri.Host == "www.googleapis.com") {
                    return Task.FromResult(Json("{\"id\":\"new-deck\",\"name\":\"New deck\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"version\":2}"));
                }
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            }));
            var options = new GoogleWorkspaceSessionOptions {
                HttpClient = httpClient,
                ExpectedAccount = "test-account@example.invalid",
                OperationReceiptSink = _ => { },
            };
            options.OperationPolicyProvider = context => {
                contexts.Add(context);
                return new GoogleWorkspaceOperationPolicy(
                    options.ExpectedAccount!, context.RequiredScopes, context.Target,
                    TestExpectedRevision(context), context.MaxRetryCount,
                    context.MaxRetryElapsedTime, context.RateLimitPolicy,
                    GoogleWorkspaceDataLossDecision.RejectPotentialLoss);
            };
            var session = new GoogleWorkspaceSession(VerifiedCredentialSource(options.ExpectedAccount!), options);

            GooglePresentationReference result = await presentation.ExportToGoogleSlidesAsync(session);

            Assert.Equal("new-deck", result.PresentationId);
            GoogleWorkspaceOperationContext batch = Assert.Single(contexts,
                context => context.MutationKind == GoogleWorkspaceMutationKind.Update);
            Assert.False(batch.PotentialDataLoss);
        }

        [Fact]
        public void BatchCompiler_MapsEditableCoreAndDeterministicIds() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.Hidden = true;
            slide.AddTextBox("Hello Slides",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80)).Paragraphs[0].Runs[0].Bold = true;
            PowerPointTextBox hiddenText = slide.AddTextBox("Hidden shape",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(110),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(40));
            hiddenText.Hidden = true;
            PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(140), Width = global::OfficeIMO.OfficeLength.Points(400), Height = global::OfficeIMO.OfficeLength.Points(160) });
            table.Rows[0].Cells[0].Text = "A1";
            table.Rows[0].Cells[0].Runs[0].Italic = true;
            slide.Notes.Text = "Speaker note";

            GoogleSlidesBatch batch = presentation.BuildGoogleSlidesBatch(new GoogleSlidesSaveOptions { Title = "Deck" });

            Assert.Single(batch.Slides);
            Assert.Equal("officeimo_slide_0001_0001", batch.Slides[0].ObjectId);
            Assert.True(batch.Slides[0].IsSkipped);
            Assert.Contains(batch.Slides[0].Elements, element => element is GoogleSlidesTextBox text && text.Text == "Hello Slides" && text.Bold);
            Assert.DoesNotContain(batch.Slides[0].Elements, element => element is GoogleSlidesTextBox text && text.Text == "Hidden shape");
            Assert.Contains(batch.Slides[0].Elements, element => element is GoogleSlidesTable grid && grid.Cells[0][0] == "A1");
            Assert.True(Assert.Single(Assert.IsType<GoogleSlidesTable>(batch.Slides[0].Elements.Single(element => element is GoogleSlidesTable))
                .StyledCells[0][0].TextRuns).Italic);
            Assert.Equal("Speaker note", batch.Slides[0].SpeakerNotes);
            Assert.Equal(1, batch.Plan.NativeTextBoxCount);
            Assert.Equal(1, batch.Plan.NativeTableCount);
        }

        [Fact]
        public void BatchCompiler_DropsMalformedRichTextColorsBeforeJsonGeneration() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();

            PowerPointTextRun run = slide
                .AddTextBox("Unsafe color",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80))
                .Paragraphs[0].Runs[0];
            run.Color = OfficeColor.Parse("FF0000");
            run.EditFixtureRunProperties(properties => properties.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val = "GG0000");

            // Remove inherited text fills from the malformed-color fixture.
            using var malformed = PowerPointPackageFixture.LoadEdited(presentation, package => {
                var part = package.PresentationPart!;
                foreach (A.DefaultRunProperties defaults in part.Presentation.DefaultTextStyle!
                             .Descendants<A.DefaultRunProperties>().Concat(part.SlideMasterParts.Single()
                                 .SlideMaster!.TextStyles!.OtherStyle!.Descendants<A.DefaultRunProperties>())) {
                    defaults.RemoveAllChildren<A.SolidFill>();
                }
            });
            GoogleSlidesTextBox text = Assert.Single(
                Assert.Single(malformed.BuildGoogleSlidesBatch().Slides)
                    .Elements.OfType<GoogleSlidesTextBox>());

            // The malformed run colour is dropped; the run may still inherit the theme text colour.
            Assert.NotEqual("GG0000", text.ForegroundColorHex);
            Assert.NotEqual("GG0000", Assert.Single(text.TextRuns).ForegroundColorHex);

            // A malformed direct fill must still allow a valid inherited theme color.
            malformed.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("2468AC"));
            using var withTheme = PowerPointPackageFixture.LoadEdited(malformed, package =>
                package.PresentationPart!.SlideMasterParts.Single().SlideMaster!.TextStyles!.OtherStyle!
                    .GetFirstChild<A.Level1ParagraphProperties>()!.GetFirstChild<A.DefaultRunProperties>()!
                    .Append(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 })));
            GoogleSlidesTextBox inherited = Assert.Single(
                Assert.Single(withTheme.BuildGoogleSlidesBatch().Slides)
                    .Elements.OfType<GoogleSlidesTextBox>());
            Assert.Equal("2468AC", inherited.ForegroundColorHex);
            Assert.Equal("2468AC", Assert.Single(inherited.TextRuns).ForegroundColorHex);
        }

        [Fact]
        public void BatchCompiler_PreservesSupportedTypographyAndMaterializesAllCaps() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Normal",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80));
            PowerPointTextRun first = textBox.Paragraphs[0].Runs[0];
            first.Strikethrough = true;
            first.Capitalization = PowerPointCapitalization.SmallCaps;
            first.Superscript();
            PowerPointTextRun second = textBox.Paragraphs[0].AddText(" caps");
            second.Capitalization = PowerPointCapitalization.AllCaps;
            second.Subscript();

            GoogleSlidesTextBox compiled = Assert.Single(
                Assert.Single(presentation.BuildGoogleSlidesBatch().Slides)
                    .Elements.OfType<GoogleSlidesTextBox>());

            Assert.Equal("Normal CAPS", compiled.Text);
            Assert.Collection(compiled.TextRuns,
                run => {
                    Assert.True(run.Strikethrough);
                    Assert.True(run.SmallCaps);
                    Assert.Equal("SUPERSCRIPT", run.BaselineOffset);
                },
                run => {
                    Assert.False(run.SmallCaps);
                    Assert.Equal("SUBSCRIPT", run.BaselineOffset);
                });
        }

        [Fact]
        public void BatchCompilerAndCheckpointProjectInternalLinksWithoutDereferencingRelativeUris() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide();
            PowerPointSlide target = presentation.AddSlide();
            PowerPointTextRun shapeRun = source.AddTextBox("Shape link").Paragraphs.Single().Runs.Single();
            PowerPointTextRun tableRun = source.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(100), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(60) })
                .GetCell(0, 0).Runs.Single();
            tableRun.Text = "Table link";
            shapeRun.Hyperlink(target);
            tableRun.Hyperlink(target);

            GoogleSlidesSlide compiled = presentation.BuildGoogleSlidesBatch().Slides[0];
            Assert.Equal("#slide-2", Assert.Single(Assert.Single(compiled.Elements.OfType<GoogleSlidesTextBox>()).TextRuns).Hyperlink);
            Assert.Equal("#slide-2", Assert.Single(Assert.Single(Assert.Single(compiled.Elements.OfType<GoogleSlidesTable>()).StyledCells).Single().TextRuns).Hyperlink);
            Assert.NotEmpty(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation).ContentHashes);

            JsonObject style = GoogleSlidesExporter.BuildTextStyle(
                bold: false, italic: false, underline: false, strikethrough: false,
                smallCaps: false, baselineOffset: null, fontSize: null, fontFamily: null,
                foregroundColorHex: null, hyperlink: "#slide-2", scale: 1D);
            Assert.Equal("officeimo_slide_0002_0001", style["link"]!["pageObjectId"]!.GetValue<string>());
        }

        [Fact]
        public void BooleanDecorationSettersWriteExplicitOffValuesOverInheritedDefaults() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointParagraph paragraph = presentation.AddSlide().AddTextBox("Plain").Paragraphs.Single();
            PowerPointTextRun run = paragraph.Runs.Single();
            paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(
                new A.DefaultRunProperties {
                    Underline = A.TextUnderlineValues.Single,
                    Strike = A.TextStrikeValues.SingleStrike
                }));

            run.Underline = false;
            run.Strikethrough = false;

            Assert.Equal(OfficeTextDecorationStyle.None, run.UnderlineStyle);
            Assert.Equal(PowerPointStrikeStyle.None, run.StrikethroughStyle);
            A.RunProperties explicitProperties = run.ReadFixtureRunProperties()!;
            Assert.Equal(A.TextUnderlineValues.None, explicitProperties.Underline!.Value);
            Assert.Equal(A.TextStrikeValues.NoStrike, explicitProperties.Strike!.Value);
            GoogleSlidesTextStyleRun projected = Assert.Single(Assert.Single(
                Assert.Single(presentation.BuildGoogleSlidesBatch().Slides).Elements.OfType<GoogleSlidesTextBox>()).TextRuns);
            Assert.False(projected.Underline);
            Assert.False(projected.Strikethrough);
        }

        [Fact]
        public void BatchCompiler_ResolvesParagraphDefaultCapsAndBaselineForTextBoxesAndTables() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox textBox = slide.AddTextBox("textbox",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80));
            PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(130), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(60) }).GetCell(0, 0);
            cell.Text = "table";
            string baselineFingerprint = string.Join("|", GoogleSlidesDiffPlanner.CreateCheckpoint(presentation).ContentHashes
                .Where(pair => pair.Key.Contains("/element/", StringComparison.Ordinal))
                .OrderBy(pair => pair.Key)
                .Select(pair => pair.Value));

            textBox.Paragraphs[0].SetFixtureParagraphProperties(new A.ParagraphProperties(
                new A.DefaultRunProperties { Capital = A.TextCapsValues.Small, Baseline = 25000 }));
            cell.Paragraphs[0].SetFixtureParagraphProperties(new A.ParagraphProperties(
                new A.DefaultRunProperties { Capital = A.TextCapsValues.Small, Baseline = -25000 }));

            GoogleSlidesSlide compiled = Assert.Single(presentation.BuildGoogleSlidesBatch().Slides);
            GoogleSlidesTextStyleRun textRun = Assert.Single(Assert.Single(compiled.Elements.OfType<GoogleSlidesTextBox>()).TextRuns);
            GoogleSlidesTextStyleRun tableRun = Assert.Single(Assert.Single(Assert.Single(compiled.Elements.OfType<GoogleSlidesTable>()).StyledCells).Single().TextRuns);

            Assert.True(textRun.SmallCaps);
            Assert.Equal("SUPERSCRIPT", textRun.BaselineOffset);
            Assert.True(tableRun.SmallCaps);
            Assert.Equal("SUBSCRIPT", tableRun.BaselineOffset);
            string styledFingerprint = string.Join("|", GoogleSlidesDiffPlanner.CreateCheckpoint(presentation).ContentHashes
                .Where(pair => pair.Key.Contains("/element/", StringComparison.Ordinal))
                .OrderBy(pair => pair.Key)
                .Select(pair => pair.Value));
            Assert.NotEqual(baselineFingerprint, styledFingerprint);
        }

        [Fact]
        public void BatchCompiler_ResolvesEastAsianAndComplexScriptThemeFonts() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.ThemeFontsForAllMasters(new PowerPointThemeFontSet(
                majorLatin: "Major Latin",
                minorLatin: "Minor Latin",
                majorEastAsian: "Major East Asian",
                minorEastAsian: "Minor East Asian",
                majorComplexScript: "Major Complex Script",
                minorComplexScript: "Minor Complex Script"));
            PowerPointParagraph paragraph = presentation.AddSlide().AddTextBox("日本語").Paragraphs[0];
            PowerPointTextRun eastAsian = paragraph.Runs[0];
            eastAsian.SetFixtureRunProperties(new A.RunProperties(new A.EastAsianFont { Typeface = "+mj-ea" }) { Language = "ja-JP" });
            PowerPointTextRun complexScript = paragraph.AddText(" العربية");
            complexScript.SetFixtureRunProperties(new A.RunProperties(new A.ComplexScriptFont { Typeface = "+mn-cs" }) { Language = "ar-SA" });

            IReadOnlyList<GoogleSlidesTextStyleRun> textRuns = Assert.Single(
                Assert.Single(presentation.BuildGoogleSlidesBatch().Slides).Elements.OfType<GoogleSlidesTextBox>()).TextRuns;

            Assert.Equal("Major East Asian", textRuns[0].FontFamily);
            Assert.Equal("Minor Complex Script", textRuns[1].FontFamily);
        }

        [Fact]
        public void BatchCompiler_SplitsMixedScriptRunAcrossFontSlots() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextRun run = presentation.AddSlide().AddTextBox("Latin 日本語 العربية").Paragraphs[0].Runs[0];
            run.SetFixtureRunProperties(new A.RunProperties(
                new A.LatinFont { Typeface = "Latin Face" },
                new A.EastAsianFont { Typeface = "East Asian Face" },
                new A.ComplexScriptFont { Typeface = "Complex Face" }));

            GoogleSlidesTextBox textBox = Assert.Single(Assert.Single(
                presentation.BuildGoogleSlidesBatch().Slides).Elements.OfType<GoogleSlidesTextBox>());

            Assert.Equal("Latin 日本語 العربية", textBox.Text);
            Assert.Collection(textBox.TextRuns,
                item => Assert.Equal("Latin Face", item.FontFamily),
                item => Assert.Equal("East Asian Face", item.FontFamily),
                item => Assert.Equal("Complex Face", item.FontFamily));
        }

        [Fact]
        public void BatchCompiler_ResolvesInheritedEmphasisAndDecorationsForTextBoxesAndTables() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox textBox = slide.AddTextBox("textbox",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80));
            PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(130), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(60) }).GetCell(0, 0);
            cell.Text = "table";
            textBox.Paragraphs[0].SetFixtureParagraphProperties(new A.ParagraphProperties(
                new A.DefaultRunProperties {
                    Bold = true,
                    Italic = true,
                    Underline = A.TextUnderlineValues.Single,
                    Strike = A.TextStrikeValues.SingleStrike
                }));
            PowerPointTextRun explicitOff = textBox.Paragraphs[0].AddText(" off");
            explicitOff.SetFixtureRunProperties(new A.RunProperties {
                Bold = false,
                Italic = false,
                Underline = A.TextUnderlineValues.None,
                Strike = A.TextStrikeValues.NoStrike
            });
            cell.Paragraphs[0].SetFixtureParagraphProperties(new A.ParagraphProperties(
                new A.DefaultRunProperties {
                    Bold = true,
                    Italic = true,
                    Underline = A.TextUnderlineValues.Single,
                    Strike = A.TextStrikeValues.SingleStrike
                }));

            GoogleSlidesSlide compiled = Assert.Single(presentation.BuildGoogleSlidesBatch().Slides);
            IReadOnlyList<GoogleSlidesTextStyleRun> textRuns = Assert.Single(compiled.Elements.OfType<GoogleSlidesTextBox>()).TextRuns;
            Assert.Equal(2, textRuns.Count);
            GoogleSlidesTextStyleRun textRun = textRuns[0];
            GoogleSlidesTextStyleRun offRun = textRuns[1];
            GoogleSlidesTextStyleRun tableRun = Assert.Single(Assert.Single(Assert.Single(compiled.Elements.OfType<GoogleSlidesTable>()).StyledCells).Single().TextRuns);

            Assert.True(textRun.Bold);
            Assert.True(textRun.Italic);
            Assert.True(textRun.Underline);
            Assert.True(textRun.Strikethrough);
            Assert.False(offRun.Bold);
            Assert.False(offRun.Italic);
            Assert.False(offRun.Underline);
            Assert.False(offRun.Strikethrough);
            Assert.True(tableRun.Bold);
            Assert.True(tableRun.Italic);
            Assert.True(tableRun.Underline);
            Assert.True(tableRun.Strikethrough);
        }

        [Fact]
        public void BatchCompiler_ResolvesApplicableTableStyleTypographyForGoogleCells() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            const string styleId = "{9A53DA13-207B-4877-931D-000000000239}";
            var styles = presentation.EnsureTableStylesPart();
            OfficeXmlNode list = styles.Root;
            byte[] style = System.Text.Encoding.UTF8.GetBytes(
                $@"<a:tblStyle xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" styleId=""{styleId}"" styleName=""Google typography"">
  <a:wholeTbl><a:tcTxStyle i=""on""><a:font><a:latin typeface=""Consolas"" /></a:font><a:srgbClr val=""112233"" /></a:tcTxStyle></a:wholeTbl>
  <a:band1H><a:tcTxStyle i=""on""><a:font><a:latin typeface=""Courier New"" /></a:font><a:srgbClr val=""445566"" /></a:tcTxStyle></a:band1H>
  <a:firstRow><a:tcTxStyle b=""on""><a:font><a:latin typeface=""Arial"" /></a:font><a:srgbClr val=""AABBCC"" /></a:tcTxStyle></a:firstRow>
  <a:nwCell><a:tcTxStyle b=""on"" i=""on""><a:font><a:latin typeface=""Times New Roman"" /></a:font><a:srgbClr val=""FF00FF"" /></a:tcTxStyle></a:nwCell>
</a:tblStyle>");
            OfficeXmlTree markup = OfficeXmlTree.Parse(style, style.Length, list.Tree!.Namespaces);
            list.RemoveChildren(OfficeXmlNamespaces.DrawingML, "tblStyle");
            list.Append(new OfficeXmlNode(markup, markup.Root));
            styles.MarkEdited();

            PowerPointTable table = slide.AddTable(3, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(30), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(120) });
            table.StyleId = styleId;
            table.FirstRow = true;
            table.FirstColumn = true;
            table.BandedRows = true;
            table.GetCell(0, 0).Text = "Corner";
            table.GetCell(0, 1).Text = "Header";
            table.GetCell(1, 0).Text = "Band";
            table.GetCell(2, 0).Text = "Body";

            GoogleSlidesTable compiled = Assert.Single(
                Assert.Single(presentation.BuildGoogleSlidesBatch().Slides)
                    .Elements.OfType<GoogleSlidesTable>());
            GoogleSlidesTextStyleRun corner = Assert.Single(compiled.StyledCells[0][0].TextRuns);
            GoogleSlidesTextStyleRun header = Assert.Single(compiled.StyledCells[0][1].TextRuns);
            GoogleSlidesTextStyleRun band = Assert.Single(compiled.StyledCells[1][0].TextRuns);
            GoogleSlidesTextStyleRun body = Assert.Single(compiled.StyledCells[2][0].TextRuns);

            Assert.True(corner.Bold);
            Assert.True(corner.Italic);
            Assert.Equal("Times New Roman", corner.FontFamily);
            Assert.Equal("FF00FF", corner.ForegroundColorHex);
            Assert.True(header.Bold);
            Assert.Equal("Arial", header.FontFamily);
            Assert.Equal("AABBCC", header.ForegroundColorHex);
            Assert.True(band.Italic);
            Assert.Equal("Courier New", band.FontFamily);
            Assert.Equal("445566", band.ForegroundColorHex);
            Assert.True(body.Italic);
            Assert.Equal("Consolas", body.FontFamily);
            Assert.Equal("112233", body.ForegroundColorHex);
            Assert.Equal("Corner", compiled.StyledCells[0][0].Text);
            Assert.Equal("Header", compiled.StyledCells[0][1].Text);
            Assert.Equal("Band", compiled.StyledCells[1][0].Text);
            Assert.Equal("Body", compiled.StyledCells[2][0].Text);
        }

        [Fact]
        public void BatchCompiler_PreservesTableFieldsAndLineBreaksInAuthoredOrder() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTableCell cell = presentation.AddSlide()
                .AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(30), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(100) })
                .GetCell(0, 0);
            PowerPointParagraph paragraph = cell.Paragraphs[0];
            paragraph.Text = "Before ";
            {
                PowerPointTextRun run = paragraph.AddField("slidenum", "2");
                run.Bold = true;
                run.Color = OfficeColor.Parse("336699");
            }
            paragraph.AddLineBreak();
            paragraph.AddText("After").Italic = true;

            PowerPointParagraphInline field = Assert.Single(paragraph.InlineNodes,
                node => node.Kind == PowerPointParagraphInlineKind.Field);
            string fieldFingerprint = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));
            field.Run!.Text = "3";
            Assert.NotEqual(fieldFingerprint, ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation)));
            field.Run.Text = "2";

            GoogleSlidesTableCell compiled = Assert.Single(Assert.Single(
                Assert.Single(
                    Assert.Single(presentation.BuildGoogleSlidesBatch().Slides)
                        .Elements.OfType<GoogleSlidesTable>())
                    .StyledCells));

            Assert.Equal("Before 2\nAfter", compiled.Text);
            Assert.Collection(compiled.TextRuns,
                run => Assert.Equal("Before ".Length, run.EndIndex),
                run => {
                    Assert.Equal("Before ".Length, run.StartIndex);
                    Assert.Equal("Before 2".Length, run.EndIndex);
                    Assert.True(run.Bold);
                    Assert.Equal("336699", run.ForegroundColorHex);
                },
                run => {
                    Assert.Equal("Before 2\n".Length, run.StartIndex);
                    Assert.Equal("Before 2\nAfter".Length, run.EndIndex);
                    Assert.True(run.Italic);
                });
        }

        [Fact]
        public void BatchCompiler_MaterializesAllCapsUsingTheRunLanguage() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextRun run = presentation.AddSlide()
                .AddTextBox("i",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80))
                .Paragraphs[0].Runs[0];
            run.Capitalization = PowerPointCapitalization.AllCaps;
            run.Language = "tr-TR";

            GoogleSlidesTextBox compiled = Assert.Single(
                Assert.Single(presentation.BuildGoogleSlidesBatch().Slides)
                    .Elements.OfType<GoogleSlidesTextBox>());

            Assert.Equal("İ", compiled.Text);
        }

        [Fact]
        public void BatchCompiler_DoesNotSendUnsupportedNativeImageFormats() {
            string svgPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".svg");
            try {
                File.WriteAllText(svgPath, "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"2\" height=\"2\"><rect width=\"2\" height=\"2\"/></svg>");
                using PowerPointDocument presentation = PowerPointDocument.Create();
                presentation.AddSlide().AddImage(svgPath,left: global::OfficeIMO.OfficeLength.Emus(0),top: global::OfficeIMO.OfficeLength.Emus(0),width: global::OfficeIMO.OfficeLength.Emus(1000),height: global::OfficeIMO.OfficeLength.Emus(1000));

                GoogleSlidesBatch batch = presentation.BuildGoogleSlidesBatch(new GoogleSlidesSaveOptions {
                    ComplexSlides = GoogleSlidesComplexSlideMode.PreferNativeAndReport,
                });

                Assert.Empty(Assert.Single(batch.Slides).Elements.OfType<GoogleSlidesImage>());
                Assert.Contains(batch.Plan.Report.Notices, notice => notice.Code == "SLIDES.IMAGE.FORMAT_SKIPPED");
            } finally {
                if (File.Exists(svgPath)) File.Delete(svgPath);
            }
        }

        [Fact]
        public void BatchCompiler_RasterizesUnmappedAutoShapesInsteadOfChangingTheirGeometry() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddShape(OfficePresetShapeType.Cloud, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(90));

            GoogleSlidesBatch batch = presentation.BuildGoogleSlidesBatch();

            GoogleSlidesSlide slide = Assert.Single(batch.Slides);
            Assert.True(slide.IsRasterized);
            Assert.Single(slide.Elements.OfType<GoogleSlidesImage>());
            Assert.Empty(slide.Elements.OfType<GoogleSlidesShape>());
            Assert.Equal(1, batch.Plan.RasterizedSlideCount);
        }

        [Fact]
        public void BatchCompiler_RasterizesMergedTablesToPreserveCellLayout() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTable table = presentation.AddSlide().AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(120) });
            table.MergeCells(0, 0, 1, 1);

            GoogleSlidesBatch batch = presentation.BuildGoogleSlidesBatch();

            GoogleSlidesSlide slide = Assert.Single(batch.Slides);
            Assert.True(slide.IsRasterized);
            Assert.Single(slide.Elements.OfType<GoogleSlidesImage>());
            Assert.Empty(slide.Elements.OfType<GoogleSlidesTable>());
            Assert.Equal(1, batch.Plan.RasterizedSlideCount);
        }

        [Fact]
        public void PlanBuilder_ReportsRasterFallbackWithoutMaterializingPngBytes() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddShape(OfficePresetShapeType.Cloud, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(90));

            GoogleSlidesBatch planningBatch = GoogleSlidesBatchCompiler.Build(
                presentation,
                new GoogleSlidesSaveOptions(),
                materializeRasterImages: false);
            GoogleSlidesTranslationPlan publicPlan = new GoogleSlidesExporter().BuildPlan(presentation);

            Assert.True(Assert.Single(planningBatch.Slides).IsRasterized);
            Assert.Empty(planningBatch.Slides[0].Elements.OfType<GoogleSlidesImage>());
            Assert.Equal(1, planningBatch.Plan.RasterizedSlideCount);
            Assert.Equal(1, publicPlan.RasterizedSlideCount);
        }

        [Fact]
        public void PlanBuilder_RasterizesOrReportsUnsupportedSlideBackgrounds() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45);

            GoogleSlidesBatch rasterPlan = GoogleSlidesBatchCompiler.Build(
                presentation,
                new GoogleSlidesSaveOptions { ComplexSlides = GoogleSlidesComplexSlideMode.RasterizeComplexSlides },
                materializeRasterImages: false);
            GoogleSlidesBatch nativePlan = GoogleSlidesBatchCompiler.Build(
                presentation,
                new GoogleSlidesSaveOptions { ComplexSlides = GoogleSlidesComplexSlideMode.PreferNativeAndReport },
                materializeRasterImages: false);

            Assert.True(Assert.Single(rasterPlan.Slides).IsRasterized);
            Assert.Empty(rasterPlan.Slides[0].Elements.OfType<GoogleSlidesImage>());
            Assert.Equal(1, rasterPlan.Plan.UnsupportedElementCount);
            Assert.False(Assert.Single(nativePlan.Slides).IsRasterized);
            Assert.Contains(nativePlan.Plan.Report.Notices, notice => notice.Code == "SLIDES.BACKGROUND.SKIPPED");
        }

        [Fact]
        public void BatchCompiler_PreservesSupportedImageBackgroundNatively() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundImage(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png"));

            GoogleSlidesBatch batch = GoogleSlidesBatchCompiler.Build(
                presentation,
                new GoogleSlidesSaveOptions(),
                materializeRasterImages: false);

            GoogleSlidesSlide compiled = Assert.Single(batch.Slides);
            Assert.False(compiled.IsRasterized);
            Assert.NotNull(compiled.BackgroundImage);
            Assert.Equal("image/png", compiled.BackgroundImage!.ContentType);
            Assert.DoesNotContain(batch.Plan.Report.Notices, notice => notice.Code == "SLIDES.BACKGROUND.SKIPPED");

            slide.AddShape(OfficePresetShapeType.Cloud, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(90));
            GoogleSlidesBatch rasterized = GoogleSlidesBatchCompiler.Build(
                presentation,
                new GoogleSlidesSaveOptions(),
                materializeRasterImages: false);
            GoogleSlidesSlide rasterizedSlide = Assert.Single(rasterized.Slides);
            Assert.True(rasterizedSlide.IsRasterized);
            Assert.Null(rasterizedSlide.BackgroundImage);
        }

        [Fact]
        public async Task Exporter_CreatesAndReplacesInitialSlideWithRevisionGuard() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide authoredSlide = presentation.AddSlide();
            authoredSlide.Hidden = true;
            authoredSlide.BackgroundColor = OfficeColor.Parse("112233");
            PowerPointTextBox mixedText = authoredSlide.AddTextBox("Hello ",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(80));
            {
                PowerPointTextRun run = mixedText.Paragraphs[0].AddText("Slides");
                run.Bold = true;
                run.Strikethrough = true;
                run.Capitalization = PowerPointCapitalization.SmallCaps;
                run.Superscript();
            }
            authoredSlide.AddTextShape(OfficePresetShapeType.RightArrow, "Next step", OfficeIMO.OfficeLength.Points(340), OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(80));
            PowerPointTableCell styledCell = authoredSlide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(130), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(60) }).GetCell(0, 0);
            styledCell.Text = "Styled cell";
            styledCell.Runs[0].Italic = true;
            styledCell.Runs[0].Underline = true;
            var batchBodies = new List<string>();
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                string uri = request.RequestUri!.AbsoluteUri;
                if (request.Method == HttpMethod.Post && uri == "https://slides.googleapis.com/v1/presentations") return Json("{\"presentationId\":\"deck-1\",\"title\":\"Deck\"}");
                if (request.Method == HttpMethod.Get && uri == "https://slides.googleapis.com/v1/presentations/deck-1") return Json("{\"presentationId\":\"deck-1\",\"title\":\"Deck\",\"revisionId\":\"revision-1\",\"slides\":[{\"objectId\":\"initial-slide\"}]}");
                if (request.Method == HttpMethod.Post && uri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchBodies.Add(await request.Content!.ReadAsStringAsync().ConfigureAwait(false));
                    return Json("{\"presentationId\":\"deck-1\",\"writeControl\":{\"requiredRevisionId\":\"revision-2\"}}");
                }
                if (request.Method == HttpMethod.Get && request.RequestUri.Host == "www.googleapis.com") return Json("{\"id\":\"deck-1\",\"name\":\"Deck\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"version\":2,\"webViewLink\":\"https://docs.google.com/presentation/d/deck-1/edit\"}");
                return new HttpResponseMessage(HttpStatusCode.NotFound) { Content = new StringContent("unexpected " + uri) };
            }));
            var session = Session(httpClient);

            GooglePresentationReference result = await presentation.ExportToGoogleSlidesAsync(session, new GoogleSlidesSaveOptions { Title = "Deck" });

            string body = Assert.Single(batchBodies);
            Assert.Contains("\"deleteObject\":{\"objectId\":\"initial-slide\"}", body);
            Assert.Contains("\"createSlide\"", body);
            Assert.Contains("\"slideProperties\":{\"isSkipped\":true},\"fields\":\"isSkipped\"", body);
            using (JsonDocument payload = JsonDocument.Parse(body)) {
                JsonElement[] requests = payload.RootElement.GetProperty("requests").EnumerateArray().ToArray();
                int keeperCreateIndex = Array.FindIndex(requests, request =>
                    request.TryGetProperty("createSlide", out JsonElement createSlide)
                    && createSlide.GetProperty("objectId").GetString()!.StartsWith("officeimo_replacement_keeper", StringComparison.Ordinal));
                Assert.True(keeperCreateIndex >= 0);
                string keeperSlideId = requests[keeperCreateIndex].GetProperty("createSlide").GetProperty("objectId").GetString()!;
                int oldSlideDeleteIndex = Array.FindIndex(requests, request =>
                    request.TryGetProperty("deleteObject", out JsonElement deleteObject)
                    && deleteObject.GetProperty("objectId").GetString() == "initial-slide");
                int authoredSlideCreateIndex = Array.FindIndex(requests, request =>
                    request.TryGetProperty("createSlide", out JsonElement createSlide)
                    && createSlide.GetProperty("objectId").GetString() == "officeimo_slide_0001_0001");
                int keeperDeleteIndex = Array.FindIndex(requests, request =>
                    request.TryGetProperty("deleteObject", out JsonElement deleteObject)
                    && deleteObject.GetProperty("objectId").GetString() == keeperSlideId);
                Assert.True(keeperCreateIndex < oldSlideDeleteIndex);
                Assert.True(oldSlideDeleteIndex < authoredSlideCreateIndex);
                Assert.True(authoredSlideCreateIndex < keeperDeleteIndex);
                JsonElement update = Assert.Single(requests, request => request.TryGetProperty("updatePageProperties", out _))
                    .GetProperty("updatePageProperties");
                Assert.Equal("officeimo_slide_0001_0001", update.GetProperty("objectId").GetString());
                Assert.Equal("pageBackgroundFill.solidFill.color", update.GetProperty("fields").GetString());
                JsonElement rgb = update.GetProperty("pageProperties").GetProperty("pageBackgroundFill")
                    .GetProperty("solidFill").GetProperty("color").GetProperty("rgbColor");
                Assert.Equal(0x11 / 255d, rgb.GetProperty("red").GetDouble(), 6);
                Assert.DoesNotContain(requests, request => request.TryGetProperty("updateSlideProperties", out JsonElement slideProperties)
                    && slideProperties.GetProperty("fields").GetString() == "background");
                JsonElement textStyle = Assert.Single(requests, request =>
                    request.TryGetProperty("updateTextStyle", out JsonElement updateTextStyle)
                    && !updateTextStyle.TryGetProperty("cellLocation", out _)
                    && updateTextStyle.GetProperty("style").TryGetProperty("bold", out _))
                    .GetProperty("updateTextStyle");
                Assert.Equal("FIXED_RANGE", textStyle.GetProperty("textRange").GetProperty("type").GetString());
                Assert.Equal(6, textStyle.GetProperty("textRange").GetProperty("startIndex").GetInt32());
                Assert.Equal(12, textStyle.GetProperty("textRange").GetProperty("endIndex").GetInt32());
                JsonElement style = textStyle.GetProperty("style");
                Assert.True(style.GetProperty("strikethrough").GetBoolean());
                Assert.True(style.GetProperty("smallCaps").GetBoolean());
                Assert.Equal("SUPERSCRIPT", style.GetProperty("baselineOffset").GetString());
                JsonElement tableTextStyle = Assert.Single(requests, request =>
                    request.TryGetProperty("updateTextStyle", out JsonElement updateTextStyle)
                    && updateTextStyle.TryGetProperty("cellLocation", out _))
                    .GetProperty("updateTextStyle");
                Assert.Equal(0, tableTextStyle.GetProperty("cellLocation").GetProperty("rowIndex").GetInt32());
                Assert.Equal(0, tableTextStyle.GetProperty("cellLocation").GetProperty("columnIndex").GetInt32());
                Assert.True(tableTextStyle.GetProperty("style").GetProperty("italic").GetBoolean());
                Assert.True(tableTextStyle.GetProperty("style").GetProperty("underline").GetBoolean());
            }
            Assert.Contains("\"createShape\"", body);
            Assert.Contains("Hello Slides", body);
            Assert.Contains("\"shapeType\":\"RIGHT_ARROW\"", body);
            Assert.Contains("Next step", body);
            Assert.Contains("\"requiredRevisionId\":\"revision-1\"", body);
            Assert.Equal("revision-2", result.RevisionId);
            Assert.Equal(2, result.DriveVersion);
        }

        [Fact]
        public async Task Exporter_ScalesAndCentersElementsToTargetPageSize() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(960),OfficeIMO.OfficeLength.Points(540));
            presentation.AddSlide().AddTextBox("Edge",global::OfficeIMO.OfficeLength.Points(800),global::OfficeIMO.OfficeLength.Points(400),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(100));
            string? batchBody = null;
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                string uri = request.RequestUri!.AbsoluteUri;
                if (request.Method == HttpMethod.Post && uri == "https://slides.googleapis.com/v1/presentations") return Json("{\"presentationId\":\"deck-scaled\"}");
                if (request.Method == HttpMethod.Get && uri == "https://slides.googleapis.com/v1/presentations/deck-scaled") {
                    return Json("{\"presentationId\":\"deck-scaled\",\"revisionId\":\"revision-1\",\"pageSize\":{\"width\":{\"magnitude\":720,\"unit\":\"PT\"},\"height\":{\"magnitude\":405,\"unit\":\"PT\"}},\"slides\":[{\"objectId\":\"initial-slide\"}]}");
                }
                if (request.Method == HttpMethod.Post && uri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchBody = await request.Content!.ReadAsStringAsync().ConfigureAwait(false);
                    return Json("{\"writeControl\":{\"requiredRevisionId\":\"revision-2\"}}");
                }
                if (request.Method == HttpMethod.Get && request.RequestUri.Host == "www.googleapis.com") return Json("{\"id\":\"deck-scaled\",\"mimeType\":\"application/vnd.google-apps.presentation\"}");
                return new HttpResponseMessage(HttpStatusCode.NotFound);
            }));

            GooglePresentationReference result = await presentation.ExportToGoogleSlidesAsync(Session(httpClient));

            using JsonDocument payload = JsonDocument.Parse(Assert.IsType<string>(batchBody));
            JsonElement shapeRequest = payload.RootElement.GetProperty("requests").EnumerateArray()
                .Single(request => request.TryGetProperty("createShape", out _));
            JsonElement properties = shapeRequest.GetProperty("createShape").GetProperty("elementProperties");
            Assert.Equal(75, properties.GetProperty("size").GetProperty("width").GetProperty("magnitude").GetDouble());
            Assert.Equal(75, properties.GetProperty("size").GetProperty("height").GetProperty("magnitude").GetDouble());
            Assert.Equal(600, properties.GetProperty("transform").GetProperty("translateX").GetDouble());
            Assert.Equal(300, properties.GetProperty("transform").GetProperty("translateY").GetDouble());
            Assert.Contains(result.Report.Notices, notice => notice.Code == "SLIDES.PAGE_SIZE.SCALED");
        }

        [Fact]
        public async Task Exporter_ProjectsPowerPointRotationIntoSlidesAffineTransform() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Rotated",global::OfficeIMO.OfficeLength.Points(10),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(40));
            textBox.Rotation = 90;
            string? batchBody = null;
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                string uri = request.RequestUri!.AbsoluteUri;
                if (request.Method == HttpMethod.Post && uri == "https://slides.googleapis.com/v1/presentations") return Json("{\"presentationId\":\"deck-rotated\"}");
                if (request.Method == HttpMethod.Get && uri == "https://slides.googleapis.com/v1/presentations/deck-rotated") {
                    return Json("{\"presentationId\":\"deck-rotated\",\"revisionId\":\"revision-1\",\"slides\":[{\"objectId\":\"initial-slide\"}]}");
                }
                if (request.Method == HttpMethod.Post && uri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchBody = await request.Content!.ReadAsStringAsync().ConfigureAwait(false);
                    return Json("{\"writeControl\":{\"requiredRevisionId\":\"revision-2\"}}");
                }
                if (request.Method == HttpMethod.Get && request.RequestUri.Host == "www.googleapis.com") return Json("{\"id\":\"deck-rotated\",\"mimeType\":\"application/vnd.google-apps.presentation\"}");
                return new HttpResponseMessage(HttpStatusCode.NotFound);
            }));

            await presentation.ExportToGoogleSlidesAsync(Session(httpClient));

            using JsonDocument payload = JsonDocument.Parse(Assert.IsType<string>(batchBody));
            JsonElement transform = payload.RootElement.GetProperty("requests").EnumerateArray()
                .Single(request => request.TryGetProperty("createShape", out _))
                .GetProperty("createShape").GetProperty("elementProperties").GetProperty("transform");
            Assert.Equal(0, transform.GetProperty("scaleX").GetDouble(), 12);
            Assert.Equal(0, transform.GetProperty("scaleY").GetDouble(), 12);
            Assert.Equal(-1, transform.GetProperty("shearX").GetDouble(), 12);
            Assert.Equal(1, transform.GetProperty("shearY").GetDouble(), 12);
            Assert.Equal(80, transform.GetProperty("translateX").GetDouble(), 12);
            Assert.Equal(-10, transform.GetProperty("translateY").GetDouble(), 12);
        }

        [Fact]
        public async Task Exporter_PreservesShapeReflectionAndBasicAppearance() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointAutoShape shape = presentation.AddSlide().AddRectangle(OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(40));
            shape.HorizontalFlip = true;
            shape.FillColor = OfficeColor.Parse("336699");
            shape.FillOpacity = 0.75D;
            shape.StrokeColor = OfficeColor.Parse("CC3300");
            shape.StrokeWidth = global::OfficeIMO.OfficeLength.Points(3);
            string? batchBody = null;
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                string uri = request.RequestUri!.AbsoluteUri;
                if (request.Method == HttpMethod.Post && uri == "https://slides.googleapis.com/v1/presentations") return Json("{\"presentationId\":\"deck-styled-shape\"}");
                if (request.Method == HttpMethod.Get && uri == "https://slides.googleapis.com/v1/presentations/deck-styled-shape") {
                    return Json("{\"presentationId\":\"deck-styled-shape\",\"revisionId\":\"revision-1\",\"slides\":[{\"objectId\":\"initial-slide\"}]}");
                }
                if (request.Method == HttpMethod.Post && uri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchBody = await request.Content!.ReadAsStringAsync().ConfigureAwait(false);
                    return Json("{\"writeControl\":{\"requiredRevisionId\":\"revision-2\"}}");
                }
                if (request.Method == HttpMethod.Get && request.RequestUri.Host == "www.googleapis.com") return Json("{\"id\":\"deck-styled-shape\",\"mimeType\":\"application/vnd.google-apps.presentation\"}");
                return new HttpResponseMessage(HttpStatusCode.NotFound);
            }));

            await presentation.ExportToGoogleSlidesAsync(Session(httpClient));

            using JsonDocument payload = JsonDocument.Parse(Assert.IsType<string>(batchBody));
            JsonElement[] requests = payload.RootElement.GetProperty("requests").EnumerateArray().ToArray();
            JsonElement transform = Assert.Single(requests, request => request.TryGetProperty("createShape", out JsonElement create)
                && create.GetProperty("shapeType").GetString() == "RECTANGLE")
                .GetProperty("createShape").GetProperty("elementProperties").GetProperty("transform");
            Assert.Equal(-1, transform.GetProperty("scaleX").GetDouble(), 12);
            Assert.Equal(1, transform.GetProperty("scaleY").GetDouble(), 12);
            Assert.Equal(110, transform.GetProperty("translateX").GetDouble(), 12);
            Assert.Equal(20, transform.GetProperty("translateY").GetDouble(), 12);

            JsonElement styleUpdate = Assert.Single(requests, request => request.TryGetProperty("updateShapeProperties", out _))
                .GetProperty("updateShapeProperties");
            Assert.Contains("shapeBackgroundFill.solidFill.color", styleUpdate.GetProperty("fields").GetString(), StringComparison.Ordinal);
            Assert.Contains("outline.outlineFill.solidFill.color", styleUpdate.GetProperty("fields").GetString(), StringComparison.Ordinal);
            JsonElement shapeProperties = styleUpdate.GetProperty("shapeProperties");
            JsonElement fill = shapeProperties.GetProperty("shapeBackgroundFill").GetProperty("solidFill");
            Assert.Equal(0.75, fill.GetProperty("alpha").GetDouble(), 12);
            Assert.Equal(0x33 / 255d, fill.GetProperty("color").GetProperty("rgbColor").GetProperty("red").GetDouble(), 12);
            JsonElement outline = shapeProperties.GetProperty("outline");
            Assert.Equal(3, outline.GetProperty("weight").GetProperty("magnitude").GetDouble(), 12);
            Assert.Equal(0xCC / 255d, outline.GetProperty("outlineFill").GetProperty("solidFill").GetProperty("color")
                .GetProperty("rgbColor").GetProperty("red").GetDouble(), 12);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task Exporter_WritesSpeakerNotesAfterSlidesExist(bool existingNotes) {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Slide body");
            slide.Notes.Text = "Presenter-only context";
            int presentationReads = 0;
            var batchBodies = new List<string>();
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                string uri = request.RequestUri!.AbsoluteUri;
                if (request.Method == HttpMethod.Post && uri == "https://slides.googleapis.com/v1/presentations") return Json("{\"presentationId\":\"deck-notes\"}");
                if (request.Method == HttpMethod.Get && uri == "https://slides.googleapis.com/v1/presentations/deck-notes") {
                    presentationReads++;
                    return presentationReads == 1
                        ? Json("{\"presentationId\":\"deck-notes\",\"revisionId\":\"revision-1\",\"slides\":[{\"objectId\":\"initial-slide\"}]}")
                        : Json(existingNotes
                            ? "{\"presentationId\":\"deck-notes\",\"revisionId\":\"revision-2\",\"slides\":[{\"objectId\":\"officeimo_slide_0001_0001\",\"slideProperties\":{\"notesPage\":{\"notesProperties\":{\"speakerNotesObjectId\":\"notes-body\"},\"pageElements\":[{\"objectId\":\"notes-body\",\"shape\":{\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Existing notes\\n\"}}]}}}]}}}] }"
                            : "{\"presentationId\":\"deck-notes\",\"revisionId\":\"revision-2\",\"slides\":[{\"objectId\":\"officeimo_slide_0001_0001\",\"slideProperties\":{\"notesPage\":{\"notesProperties\":{\"speakerNotesObjectId\":\"notes-body\"},\"pageElements\":[{\"objectId\":\"notes-body\",\"shape\":{\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"\\n\"}}]}}}]}}}] }");
                }
                if (request.Method == HttpMethod.Post && uri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchBodies.Add(await request.Content!.ReadAsStringAsync().ConfigureAwait(false));
                    string revision = batchBodies.Count == 1 ? "revision-2" : "revision-3";
                    return Json("{\"presentationId\":\"deck-notes\",\"writeControl\":{\"requiredRevisionId\":\"" + revision + "\"}}");
                }
                if (request.Method == HttpMethod.Get && request.RequestUri.Host == "www.googleapis.com") return Json("{\"id\":\"deck-notes\",\"name\":\"Notes\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"version\":3}");
                return new HttpResponseMessage(HttpStatusCode.NotFound) { Content = new StringContent("unexpected " + uri) };
            }));

            GooglePresentationReference result = await presentation.ExportToGoogleSlidesAsync(Session(httpClient));

            Assert.Equal(2, presentationReads);
            Assert.Equal(2, batchBodies.Count);
            if (existingNotes) {
                Assert.Contains("\"deleteText\":{\"objectId\":\"notes-body\"", batchBodies[1]);
            } else {
                Assert.DoesNotContain("\"deleteText\":{\"objectId\":\"notes-body\"", batchBodies[1]);
            }
            Assert.Contains("Presenter-only context", batchBodies[1]);
            Assert.Contains("\"requiredRevisionId\":\"revision-2\"", batchBodies[1]);
            Assert.Equal("revision-3", result.RevisionId);
        }

        [Fact]
        public async Task Exporter_OverwriteLatest_DoesNotSendRevisionGuard() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Replacement");
            string? batchBody = null;
            int presentationReads = 0;
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "slides.googleapis.com") {
                    presentationReads++;
                    string revision = presentationReads == 1 ? "remote" : "fresh";
                    return Json("{\"presentationId\":\"existing\",\"revisionId\":\"" + revision + "\",\"slides\":[]}");
                }
                if (request.Method == HttpMethod.Post && request.RequestUri!.AbsoluteUri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchBody = await request.Content!.ReadAsStringAsync().ConfigureAwait(false);
                    return Json("{\"presentationId\":\"existing\"}");
                }
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "www.googleapis.com") return Json("{\"id\":\"existing\",\"name\":\"Existing\",\"mimeType\":\"application/vnd.google-apps.presentation\"}");
                return new HttpResponseMessage(HttpStatusCode.NotFound);
            }));

            GooglePresentationReference result = await presentation.ExportToGoogleSlidesAsync(Session(httpClient), new GoogleSlidesSaveOptions {
                Location = new GoogleDriveFileLocation { ExistingFileId = "existing" },
                Replace = new GoogleSlidesReplaceOptions { ConflictMode = GoogleSlidesRevisionConflictMode.OverwriteLatest },
            });

            Assert.NotNull(batchBody);
            Assert.DoesNotContain("writeControl", batchBody);
            Assert.Equal(2, presentationReads);
            Assert.Equal("fresh", result.RevisionId);
        }

        [Fact]
        public async Task Exporter_RejectsStaleExistingRevisionBeforeMutation() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Local");
            int mutations = 0;
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"existing\",\"capabilities\":{\"canEdit\":true}}"));
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "slides.googleapis.com") return Task.FromResult(Json("{\"presentationId\":\"existing\",\"revisionId\":\"remote\",\"slides\":[]}"));
                if (request.Method == HttpMethod.Post) mutations++;
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            }));

            GoogleWorkspaceConflictException exception = await Assert.ThrowsAsync<GoogleWorkspaceConflictException>(() => presentation.ExportToGoogleSlidesAsync(Session(httpClient), new GoogleSlidesSaveOptions {
                Location = new GoogleDriveFileLocation { ExistingFileId = "existing" },
                Replace = new GoogleSlidesReplaceOptions { ExpectedRevisionId = "observed" },
            }));

            Assert.Equal("observed", exception.ExpectedVersion);
            Assert.Equal("remote", exception.ActualVersion);
            Assert.Equal(0, mutations);
        }

        [Fact]
        public async Task Exporter_RejectsFolderFromUnexpectedSharedDriveBeforeTemplateCopy() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Local");
            int mutations = 0;
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "www.googleapis.com") {
                    return Task.FromResult(Json("{\"id\":\"folder-1\",\"name\":\"Folder\",\"mimeType\":\"application/vnd.google-apps.folder\",\"driveId\":\"drive-a\"}"));
                }
                if (request.Method != HttpMethod.Get) mutations++;
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            }));

            InvalidOperationException exception = await Assert.ThrowsAsync<InvalidOperationException>(() => presentation.ExportToGoogleSlidesAsync(
                Session(httpClient),
                new GoogleSlidesSaveOptions {
                    TemplatePresentationId = "template-1",
                    Location = new GoogleDriveFileLocation { FolderId = "folder-1", DriveId = "drive-b" },
                }));

            Assert.Contains("drive-a", exception.Message, StringComparison.Ordinal);
            Assert.Contains("drive-b", exception.Message, StringComparison.Ordinal);
            Assert.Equal(0, mutations);
        }

        [Fact]
        public async Task Exporter_PreservesInvalidRequestDiagnosticsWhenRevisionStillMatches() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Local");
            int presentationReads = 0;
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"existing\",\"capabilities\":{\"canEdit\":true}}"));
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "slides.googleapis.com") {
                    presentationReads++;
                    return Task.FromResult(Json("{\"presentationId\":\"existing\",\"revisionId\":\"observed\",\"slides\":[]}"));
                }
                if (request.Method == HttpMethod.Post && request.RequestUri!.AbsoluteUri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.BadRequest) {
                        Content = new StringContent("{\"error\":{\"status\":\"INVALID_ARGUMENT\",\"message\":\"Invalid requests[0].createShape\"}}", Encoding.UTF8, "application/json")
                    });
                }
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            }));

            GoogleWorkspaceApiException exception = await Assert.ThrowsAsync<GoogleWorkspaceApiException>(() => presentation.ExportToGoogleSlidesAsync(Session(httpClient), new GoogleSlidesSaveOptions {
                Location = new GoogleDriveFileLocation { ExistingFileId = "existing" },
                Replace = new GoogleSlidesReplaceOptions { ExpectedRevisionId = "observed" },
            }));

            Assert.Contains("Invalid requests[0].createShape", exception.ResponseBody);
            Assert.Equal(2, presentationReads);
        }

        [Fact]
        public async Task Exporter_ClassifiesBatchFailureAsConflictAfterRevisionChanges() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Local");
            int presentationReads = 0;
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"existing\",\"capabilities\":{\"canEdit\":true}}"));
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "slides.googleapis.com") {
                    presentationReads++;
                    string revision = presentationReads == 1 ? "observed" : "remote";
                    return Task.FromResult(Json("{\"presentationId\":\"existing\",\"revisionId\":\"" + revision + "\",\"slides\":[]}"));
                }
                if (request.Method == HttpMethod.Post && request.RequestUri!.AbsoluteUri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.BadRequest) {
                        Content = new StringContent("{\"error\":{\"status\":\"INVALID_ARGUMENT\"}}", Encoding.UTF8, "application/json")
                    });
                }
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
            }));

            GoogleWorkspaceConflictException exception = await Assert.ThrowsAsync<GoogleWorkspaceConflictException>(() => presentation.ExportToGoogleSlidesAsync(Session(httpClient), new GoogleSlidesSaveOptions {
                Location = new GoogleDriveFileLocation { ExistingFileId = "existing" },
                Replace = new GoogleSlidesReplaceOptions { ExpectedRevisionId = "observed" },
            }));

            Assert.Equal("observed", exception.ExpectedVersion);
            Assert.Equal("remote", exception.ActualVersion);
            Assert.Equal(2, presentationReads);
        }

        [Fact]
        public async Task Exporter_PreservesLaterBatchDiagnosticsWhenActiveRevisionStillMatches() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Local");
            slide.Notes.Text = "Notes";
            int presentationReads = 0;
            int batchWrites = 0;
            var batchBodies = new List<string>();
            using var httpClient = new HttpClient(new DelegateHandler(async request => {
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "www.googleapis.com") return Json("{\"id\":\"existing\",\"capabilities\":{\"canEdit\":true}}");
                if (request.Method == HttpMethod.Get && request.RequestUri!.Host == "slides.googleapis.com") {
                    presentationReads++;
                    return presentationReads == 1
                        ? Json("{\"presentationId\":\"existing\",\"revisionId\":\"observed\",\"slides\":[]}")
                        : Json("{\"presentationId\":\"existing\",\"revisionId\":\"revision-2\",\"slides\":[{\"objectId\":\"officeimo_slide_0001_0001\",\"slideProperties\":{\"notesPage\":{\"notesProperties\":{\"speakerNotesObjectId\":\"notes-body\"}}}}]}");
                }
                if (request.Method == HttpMethod.Post && request.RequestUri!.AbsoluteUri.EndsWith(":batchUpdate", StringComparison.Ordinal)) {
                    batchWrites++;
                    batchBodies.Add(await request.Content!.ReadAsStringAsync().ConfigureAwait(false));
                    if (batchWrites == 1) return Json("{\"writeControl\":{\"requiredRevisionId\":\"revision-2\"}}");
                    return new HttpResponseMessage(HttpStatusCode.BadRequest) {
                        Content = new StringContent("{\"error\":{\"status\":\"INVALID_ARGUMENT\",\"message\":\"Invalid speaker notes request\"}}", Encoding.UTF8, "application/json")
                    };
                }
                return new HttpResponseMessage(HttpStatusCode.NotFound);
            }));

            GoogleWorkspaceApiException exception = await Assert.ThrowsAsync<GoogleWorkspaceApiException>(() => presentation.ExportToGoogleSlidesAsync(Session(httpClient), new GoogleSlidesSaveOptions {
                Location = new GoogleDriveFileLocation { ExistingFileId = "existing" },
                Replace = new GoogleSlidesReplaceOptions { ExpectedRevisionId = "observed" },
            }));

            Assert.Contains("Invalid speaker notes request", exception.ResponseBody);
            Assert.Equal(3, presentationReads);
            Assert.Equal(2, batchWrites);
            Assert.Contains("\"requiredRevisionId\":\"revision-2\"", batchBodies[1]);
        }

        [Fact]
        public async Task NativeImporter_RejectsFilesThatCannotBeDownloaded() {
            int nativeReads = 0;
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") {
                    return Task.FromResult(Json("{\"id\":\"deck-blocked\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"capabilities\":{\"canDownload\":false}}"));
                }
                nativeReads++;
                return Task.FromResult(Json("{\"presentationId\":\"deck-blocked\"}"));
            }));

            InvalidOperationException exception = await Assert.ThrowsAsync<InvalidOperationException>(() =>
                new GoogleSlidesImporter().ImportAsync("deck-blocked", Session(httpClient), new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native }));

            Assert.Contains("cannot be exported", exception.Message, StringComparison.Ordinal);
            Assert.Equal(0, nativeReads);
        }

        [Fact]
        public async Task NativeImporter_ProjectsTextTableAndNotesWhenDownloadIsAllowed() {
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"deck-import\",\"name\":\"Import\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"version\":4,\"capabilities\":{\"canDownload\":true}}"));
                const string slides = "{\"presentationId\":\"deck-import\",\"title\":\"Import\",\"revisionId\":\"r4\",\"pageSize\":{\"width\":{\"magnitude\":720,\"unit\":\"PT\"},\"height\":{\"magnitude\":405,\"unit\":\"PT\"}},\"slides\":[{\"objectId\":\"slide-1\",\"pageProperties\":{\"pageBackgroundFill\":{\"solidFill\":{\"color\":{\"rgbColor\":{\"red\":0.2,\"green\":0.4,\"blue\":0.6}}}}},\"pageElements\":[{\"objectId\":\"text-1\",\"size\":{\"width\":{\"magnitude\":300,\"unit\":\"PT\"},\"height\":{\"magnitude\":80,\"unit\":\"PT\"}},\"transform\":{\"translateX\":20,\"translateY\":30,\"unit\":\"PT\"},\"shape\":{\"shapeType\":\"TEXT_BOX\",\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Imported \",\"style\":{\"bold\":true,\"strikethrough\":true,\"smallCaps\":true,\"baselineOffset\":\"SUPERSCRIPT\",\"foregroundColor\":{\"opaqueColor\":{\"rgbColor\":{\"red\":0.2,\"green\":0.4,\"blue\":0.6}}}}}},{\"textRun\":{\"content\":\"text\\n\",\"style\":{\"italic\":true,\"underline\":true,\"baselineOffset\":\"SUBSCRIPT\",\"foregroundColor\":{\"opaqueColor\":{\"rgbColor\":{\"red\":0.8,\"green\":0.2,\"blue\":0.1}}}}}}]}}},{\"objectId\":\"shape-1\",\"size\":{\"width\":{\"magnitude\":120,\"unit\":\"PT\"},\"height\":{\"magnitude\":60,\"unit\":\"PT\"}},\"transform\":{\"translateX\":400,\"translateY\":30,\"unit\":\"PT\"},\"shape\":{\"shapeType\":\"RECTANGLE\",\"shapeProperties\":{\"shapeBackgroundFill\":{\"propertyState\":\"RENDERED\",\"solidFill\":{\"color\":{\"rgbColor\":{\"red\":0.8,\"green\":0.4,\"blue\":0.2}},\"alpha\":0.75}},\"outline\":{\"propertyState\":\"RENDERED\",\"outlineFill\":{\"solidFill\":{\"color\":{\"rgbColor\":{\"red\":0.2,\"green\":0.4,\"blue\":0.6}}}},\"weight\":{\"magnitude\":2.5,\"unit\":\"PT\"}}}}},{\"objectId\":\"table-1\",\"size\":{\"width\":{\"magnitude\":300,\"unit\":\"PT\"},\"height\":{\"magnitude\":100,\"unit\":\"PT\"}},\"transform\":{\"translateX\":30,\"translateY\":130,\"unit\":\"PT\"},\"table\":{\"rows\":1,\"columns\":1,\"tableRows\":[{\"tableCells\":[{\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Cell\\n\"}}]}}]}]}}],\"slideProperties\":{\"isSkipped\":true,\"notesPage\":{\"notesProperties\":{\"speakerNotesObjectId\":\"notes-body\"},\"pageElements\":[{\"objectId\":\"notes-body\",\"shape\":{\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Imported notes\\n\"}}]}}}]}}}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync("deck-import", Session(httpClient), new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });
            using (imported.Document) {
                PowerPointSlide slide = Assert.Single(imported.Document.Slides);
                Assert.True(slide.Hidden);
                Assert.Equal(OfficeColor.Parse("336699"), slide.BackgroundColor);
                PowerPointTextBox importedText = Assert.Single(slide.TextBoxes, text => text.Text == "Imported text");
                IReadOnlyList<PowerPointTextRun> importedRuns = Assert.Single(importedText.Paragraphs).Runs;
                Assert.Collection(importedRuns,
                    run => {
                        Assert.Equal("Imported ", run.Text);
                        Assert.True(run.Bold);
                        Assert.True(run.Strikethrough);
                        Assert.Equal(PowerPointCapitalization.SmallCaps, run.Capitalization);
                        Assert.True(run.BaselinePercent > 0);
                        Assert.Equal(OfficeColor.Parse("336699"), run.Color);
                    },
                    run => {
                        Assert.Equal("text", run.Text);
                        Assert.True(run.Italic);
                        Assert.True(run.Underline);
                        Assert.True(run.BaselinePercent < 0);
                        Assert.Equal(OfficeColor.Parse("CC331A"), run.Color);
                    });
                GoogleSlidesTextBox roundTripText = Assert.Single(
                    Assert.Single(GoogleSlidesBatchCompiler.Build(imported.Document, new GoogleSlidesSaveOptions()).Slides)
                        .Elements.OfType<GoogleSlidesTextBox>());
                Assert.Collection(roundTripText.TextRuns,
                    run => {
                        Assert.Equal(0, run.StartIndex);
                        Assert.Equal(9, run.EndIndex);
                        Assert.True(run.Bold);
                        Assert.True(run.Strikethrough);
                        Assert.True(run.SmallCaps);
                        Assert.Equal("SUPERSCRIPT", run.BaselineOffset);
                        Assert.Equal("336699", run.ForegroundColorHex);
                    },
                    run => {
                        Assert.Equal(9, run.StartIndex);
                        Assert.Equal(13, run.EndIndex);
                        Assert.True(run.Italic);
                        Assert.True(run.Underline);
                        Assert.Equal("SUBSCRIPT", run.BaselineOffset);
                        Assert.Equal("CC331A", run.ForegroundColorHex);
                    });
                PowerPointAutoShape importedShape = Assert.Single(slide.Shapes.OfType<PowerPointAutoShape>());
                Assert.Equal(OfficePresetShapeType.Rectangle, importedShape.ShapeType);
                Assert.Equal(OfficeColor.Parse("CC6633BF"), importedShape.FillColor);
                Assert.Equal(0.75D, importedShape.FillOpacity!.Value, 3);
                Assert.Equal(OfficeColor.Parse("336699"), importedShape.StrokeColor);
                Assert.Equal(2.5d, importedShape.StrokeWidth?.ToPoints());
                Assert.Equal("Cell", Assert.Single(slide.Tables).Rows[0].Cells[0].Text);
                Assert.Equal("Imported notes", slide.Notes.Text);
                Assert.Equal("r4", imported.Source.RevisionId);
                GoogleSlidesShape roundTripShape = Assert.Single(
                    Assert.Single(GoogleSlidesBatchCompiler.Build(imported.Document, new GoogleSlidesSaveOptions()).Slides)
                        .Elements.OfType<GoogleSlidesShape>());
                Assert.Equal("CC6633", roundTripShape.Style.FillColorHex);
                Assert.Equal(25, roundTripShape.Style.FillTransparencyPercent);
                Assert.Equal("336699", roundTripShape.Style.OutlineColorHex);
                Assert.Equal(2.5d, roundTripShape.Style.OutlineWidthPoints);
            }
        }

        [Fact]
        public async Task NativeImporter_PreservesGeometryForTextBearingShapes() {
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") {
                    return Task.FromResult(Json("{\"id\":\"deck-text-shape\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"capabilities\":{\"canDownload\":true}}"));
                }
                const string slides = "{\"presentationId\":\"deck-text-shape\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"arrow-1\",\"size\":{\"width\":{\"magnitude\":180,\"unit\":\"PT\"},\"height\":{\"magnitude\":60,\"unit\":\"PT\"}},\"transform\":{\"translateX\":20,\"translateY\":30,\"unit\":\"PT\"},\"shape\":{\"shapeType\":\"RIGHT_ARROW\",\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Next step\",\"style\":{\"bold\":true}}}]}}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync(
                "deck-text-shape",
                Session(httpClient),
                new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });

            using (imported.Document) {
                PowerPointTextBox shape = Assert.Single(
                    Assert.Single(imported.Document.Slides).TextBoxes,
                    candidate => candidate.Text == "Next step");
                Assert.Equal(OfficePresetShapeType.RightArrow, shape.ShapeType);
                Assert.True(shape.Paragraphs[0].Runs[0].Bold);
            }
        }

        [Fact]
        public async Task NativeImporter_PreservesRotationAndReportsUnrepresentableShear() {
            byte[] gif = Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=");
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") {
                    return Task.FromResult(Json("{\"id\":\"deck-transform\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"capabilities\":{\"canDownload\":true}}"));
                }
                if (request.RequestUri.Host == "lh3.googleusercontent.com") {
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(gif) });
                }
                const string slides = "{\"presentationId\":\"deck-transform\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"shape-rotated\",\"size\":{\"width\":{\"magnitude\":80,\"unit\":\"PT\"},\"height\":{\"magnitude\":40,\"unit\":\"PT\"}},\"transform\":{\"scaleX\":0,\"scaleY\":0,\"shearX\":-1,\"shearY\":1,\"translateX\":100,\"translateY\":50,\"unit\":\"PT\"},\"shape\":{\"shapeType\":\"RECTANGLE\"}},{\"objectId\":\"table-rotated\",\"size\":{\"width\":{\"magnitude\":100,\"unit\":\"PT\"},\"height\":{\"magnitude\":40,\"unit\":\"PT\"}},\"transform\":{\"scaleX\":0,\"scaleY\":0,\"shearX\":-1,\"shearY\":1,\"translateX\":200,\"translateY\":50,\"unit\":\"PT\"},\"table\":{\"rows\":1,\"columns\":1,\"tableRows\":[{\"tableCells\":[{\"text\":{\"textElements\":[]}}]}]}},{\"objectId\":\"image-rotated\",\"size\":{\"width\":{\"magnitude\":60,\"unit\":\"PT\"},\"height\":{\"magnitude\":30,\"unit\":\"PT\"}},\"transform\":{\"scaleX\":0,\"scaleY\":0,\"shearX\":-1,\"shearY\":1,\"translateX\":300,\"translateY\":50,\"unit\":\"PT\"},\"image\":{\"contentUrl\":\"https://lh3.googleusercontent.com/image.gif\"}},{\"objectId\":\"shape-skewed\",\"size\":{\"width\":{\"magnitude\":80,\"unit\":\"PT\"},\"height\":{\"magnitude\":40,\"unit\":\"PT\"}},\"transform\":{\"scaleX\":1,\"scaleY\":1,\"shearX\":0.25,\"translateX\":400,\"translateY\":50,\"unit\":\"PT\"},\"shape\":{\"shapeType\":\"RECTANGLE\"}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync(
                "deck-transform",
                Session(httpClient),
                new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });

            using (imported.Document) {
                PowerPointSlide slide = Assert.Single(imported.Document.Slides);
                PowerPointAutoShape rotatedShape = Assert.Single(slide.Shapes.OfType<PowerPointAutoShape>(), shape => shape.Name == "shape-rotated");
                Assert.Equal(90d, rotatedShape.Rotation ?? 0, 6);
                Assert.Equal(40d, rotatedShape.Left.ToPoints(), 6);
                Assert.Equal(70d, rotatedShape.Top.ToPoints(), 6);
                Assert.Equal(90d, Assert.Single(slide.Tables).Rotation ?? 0, 6);
                Assert.Equal(90d, Assert.Single(slide.Images).Rotation ?? 0, 6);
                Assert.Contains(imported.Report.Notices, notice => notice.Code == "SLIDES.IMPORT.TRANSFORM_PARTIAL"
                    && notice.Message.Contains("shape-skewed", StringComparison.Ordinal));
            }
        }

        [Fact]
        public async Task NativeImporter_PreservesGifImages() {
            byte[] gif = Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=");
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"deck-gif\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"capabilities\":{\"canDownload\":true}}"));
                if (request.RequestUri.Host == "lh3.googleusercontent.com") {
                    Assert.Equal("https://lh3.googleusercontent.com/image.gif", request.RequestUri.AbsoluteUri);
                    Assert.Null(request.Headers.Authorization);
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(gif) });
                }
                const string slides = "{\"presentationId\":\"deck-gif\",\"pageSize\":{\"width\":{\"magnitude\":720,\"unit\":\"PT\"},\"height\":{\"magnitude\":405,\"unit\":\"PT\"}},\"slides\":[{\"objectId\":\"slide-1\",\"pageProperties\":{\"pageBackgroundFill\":{\"stretchedPictureFill\":{\"contentUrl\":\"https://lh3.googleusercontent.com/image.gif\"}}},\"pageElements\":[{\"objectId\":\"image-1\",\"size\":{\"width\":{\"magnitude\":100,\"unit\":\"PT\"},\"height\":{\"magnitude\":100,\"unit\":\"PT\"}},\"transform\":{\"translateX\":20,\"translateY\":30,\"unit\":\"PT\"},\"image\":{\"contentUrl\":\"https://lh3.googleusercontent.com/image.gif\"}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync("deck-gif", Session(httpClient, quotaUser: "tenant-user"), new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });
            using (imported.Document) {
                PowerPointSlide slide = Assert.Single(imported.Document.Slides);
                PowerPointImage picture = Assert.Single(slide.Images);
                Assert.Equal("image/gif", picture.ContentType);
                Assert.Equal(PowerPointSlideBackgroundKind.Image, slide.GetBackground().Kind);
                Assert.Equal("image/gif", slide.GetBackground().ImageContentType);
                Assert.DoesNotContain(imported.Report.Notices, notice => notice.Code == "SLIDES.IMPORT.IMAGE_FALLBACK");
                Assert.DoesNotContain(imported.Report.Notices, notice => notice.Code == "SLIDES.IMPORT.BACKGROUND_IMAGE_FALLBACK");
            }
        }

        [Fact]
        public async Task NativeImporter_RejectsUntrustedImageContentUrls() {
            int untrustedRequests = 0;
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") {
                    return Task.FromResult(Json(
                        "{\"id\":\"deck-untrusted\",\"mimeType\":\"application/vnd.google-apps.presentation\"}"));
                }
                if (request.RequestUri.Host == "attacker.example.test") {
                    untrustedRequests++;
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) {
                        Content = new ByteArrayContent(new byte[1])
                    });
                }
                const string slides = "{\"presentationId\":\"deck-untrusted\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"image-1\",\"size\":{\"width\":{\"magnitude\":100,\"unit\":\"PT\"},\"height\":{\"magnitude\":100,\"unit\":\"PT\"}},\"image\":{\"contentUrl\":\"https://attacker.example.test/image.png\"}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter()
                .ImportAsync("deck-untrusted", Session(httpClient),
                    new GoogleSlidesImportOptions {
                        Mode = GoogleWorkspaceImportMode.Native
                    });

            using (imported.Document) {
                Assert.Equal(0, untrustedRequests);
                Assert.Empty(Assert.Single(imported.Document.Slides).Images);
                Assert.Contains(imported.Report.Notices, notice =>
                    notice.Code == "SLIDES.IMPORT.IMAGE_FALLBACK");
            }
        }

        [Fact]
        public async Task NativeImporter_EnforcesPerImageResponseLimit() {
            byte[] gif = Convert.FromBase64String(
                "R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=");
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") {
                    return Task.FromResult(Json(
                        "{\"id\":\"deck-image-limit\",\"mimeType\":\"application/vnd.google-apps.presentation\"}"));
                }
                if (request.RequestUri.Host == "lh3.googleusercontent.com") {
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) {
                        Content = new ByteArrayContent(gif)
                    });
                }
                const string slides = "{\"presentationId\":\"deck-image-limit\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"image-1\",\"size\":{\"width\":{\"magnitude\":100,\"unit\":\"PT\"},\"height\":{\"magnitude\":100,\"unit\":\"PT\"}},\"image\":{\"contentUrl\":\"https://lh3.googleusercontent.com/image.gif\"}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter()
                .ImportAsync("deck-image-limit", Session(httpClient),
                    new GoogleSlidesImportOptions {
                        Mode = GoogleWorkspaceImportMode.Native,
                        MaxImageBytes = 8
                    });

            using (imported.Document) {
                Assert.Empty(Assert.Single(imported.Document.Slides).Images);
                Assert.Contains(imported.Report.Notices, notice =>
                    notice.Code == "SLIDES.IMPORT.IMAGE_FALLBACK");
            }
        }

        [Fact]
        public void DiffPlanner_DetectsIndependentEdits() {
            var checkpoint = new GoogleSlidesSyncCheckpoint { HashFormatVersion = 1 }; checkpoint.ContentHashes["slide/1"] = "base";
            List<GoogleSlidesDiffItem> items = GoogleSlidesDiffPlanner.Compare(new Dictionary<string, string> { ["slide/1"] = "local" }, new Dictionary<string, string> { ["slide/1"] = "remote" }, checkpoint);
            Assert.Equal(GoogleWorkspaceDiffKind.Conflict, Assert.Single(items).Kind);
        }

        [Fact]
        public async Task DiffPlanner_RejectsUnversionedCheckpointBeforeRemoteRead() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Unchanged");
            var legacyCheckpoint = new GoogleSlidesSyncCheckpoint { RevisionId = "observed-revision" };
            legacyCheckpoint.ContentHashes["presentation/size"] = "old-culture-dependent-hash";
            int requests = 0;
            using var httpClient = new HttpClient(new DelegateHandler(_ => {
                requests++;
                throw new InvalidOperationException("No remote request should be made for a legacy checkpoint.");
            }));

            InvalidOperationException error = await Assert.ThrowsAsync<InvalidOperationException>(() =>
                GoogleSlidesDiffPlanner.BuildAsync(presentation, "deck-legacy", Session(httpClient), legacyCheckpoint));

            Assert.Contains("CreateCheckpoint", error.Message);
            Assert.Equal(0, requests);
        }

        [Fact]
        public async Task DiffPlanner_RejectsEarlierInvariantCheckpointBeforeRemoteRead() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.SlideSize.Width= OfficeIMO.OfficeLength.Emus(1270);
            GoogleSlidesSyncCheckpoint prior = GoogleSlidesDiffPlanner.CreateCheckpoint(presentation);
            prior.HashFormatVersion = 2;
            int requests = 0;
            using var httpClient = new HttpClient(new DelegateHandler(_ => {
                requests++;
                throw new InvalidOperationException("No remote request should be made for an older hash format.");
            }));

            await Assert.ThrowsAsync<InvalidOperationException>(() =>
                GoogleSlidesDiffPlanner.BuildAsync(presentation, "deck-old-format", Session(httpClient), prior));
            Assert.Equal(0, requests);
        }

        [Fact]
        public void DiffPlanner_HashesPictureContentAndCrop() {
            byte[] firstImage = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
            byte[] secondImage = (byte[])firstImage.Clone();
            secondImage[secondImage.Length - 12] ^= 0x01;
            using PowerPointDocument presentation = PowerPointDocument.Create();
            using var firstStream = new MemoryStream(firstImage);
            PowerPointImage picture = presentation.AddSlide().AddImage(firstStream);
            string baseline = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));

            using (var secondStream = new MemoryStream(secondImage)) picture.ReplaceImage(secondStream);
            string contentChanged = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));
            picture.CropPercent(10, 0, 0, 0);
            string cropChanged = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));

            Assert.NotEqual(baseline, contentChanged);
            Assert.NotEqual(contentChanged, cropChanged);
        }

        [Fact]
        public void DiffPlanner_CheckpointHashesAreStableAcrossCultures() {
            byte[] imageBytes = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45.5D);
            PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(20.25D), OfficeIMO.OfficeLength.Points(30.5D), OfficeIMO.OfficeLength.Points(160.75D), OfficeIMO.OfficeLength.Points(90.125D));
            shape.Rotation = 22.5D;
            shape.StrokeWidth = global::OfficeIMO.OfficeLength.Points(1.25D);
            using var imageStream = new MemoryStream(imageBytes);
            PowerPointImage picture = slide.AddImage(imageStream, OfficeIMO.OfficeLength.Points(10.5D), OfficeIMO.OfficeLength.Points(20.25D), OfficeIMO.OfficeLength.Points(40.75D), OfficeIMO.OfficeLength.Points(30.5D));
            picture.CropPercent(10, 5, 0, 0);

            CultureInfo previousCulture = CultureInfo.CurrentCulture;
            try {
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
                GoogleSlidesSyncCheckpoint baseline = GoogleSlidesDiffPlanner.CreateCheckpoint(presentation);
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
                GoogleSlidesSyncCheckpoint switched = GoogleSlidesDiffPlanner.CreateCheckpoint(presentation);

                Assert.Equal(1, baseline.HashFormatVersion);
                Assert.Equal(baseline.HashFormatVersion, switched.HashFormatVersion);
                Assert.Equal(baseline.ContentHashes.Count, switched.ContentHashes.Count);
                foreach (KeyValuePair<string, string> pair in baseline.ContentHashes) {
                    Assert.Equal(pair.Value, switched.ContentHashes[pair.Key]);
                }
            } finally {
                CultureInfo.CurrentCulture = previousCulture;
            }
        }

        [Fact]
        public void DiffPlanner_CheckpointSizeHashIsPortableAcrossRuntimes() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.SlideSize.Width= OfficeIMO.OfficeLength.Emus(1234567);
            presentation.SlideSize.Height= OfficeIMO.OfficeLength.Emus(2345678);

            GoogleSlidesSyncCheckpoint checkpoint = GoogleSlidesDiffPlanner.CreateCheckpoint(presentation);

            Assert.Equal(1, checkpoint.HashFormatVersion);
            Assert.Equal("395504268C5C405FC435ED88ED9A50F37AC3472CADC5B5B062647085A77C37E5",
                checkpoint.ContentHashes["presentation/size"]);
        }

        [Fact]
        public void DiffPlanner_HashesNativeGeometryAndEffectiveTextStyle() {
            string ShapeHash(OfficePresetShapeType shapeType) {
                using PowerPointDocument presentation = PowerPointDocument.Create();
                PowerPointAutoShape shape = presentation.AddSlide().AddShape(shapeType, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(90));
                Assert.Equal(shapeType, shape.ShapeType);
                return ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));
            }

            Assert.NotEqual(ShapeHash(OfficePresetShapeType.Rectangle), ShapeHash(OfficePresetShapeType.RightArrow));

            using PowerPointDocument transformedPresentation = PowerPointDocument.Create();
            PowerPointAutoShape transformedShape = transformedPresentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(160), OfficeIMO.OfficeLength.Points(90));
            string unrotated = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(transformedPresentation));
            transformedShape.Rotation = 30;
            string rotated = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(transformedPresentation));
            Assert.NotEqual(unrotated, rotated);

            using PowerPointDocument styledPresentation = PowerPointDocument.Create();
            PowerPointTextBox textBox = styledPresentation.AddSlide().AddTextBox("Styled text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(180),global::OfficeIMO.OfficeLength.Points(60));
            PowerPointTextRun run = Assert.Single(Assert.Single(textBox.Paragraphs).Runs);
            string baseline = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(styledPresentation));

            run.Bold = true;
            run.FontSize = global::OfficeIMO.OfficeLength.Points(18);
            run.FontFamily = "Aptos";
            run.Color = OfficeColor.Parse("336699");
            run.Underline = true;
            run.Hyperlink = new Uri("https://example.test/");
            string styled = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(styledPresentation));

            Assert.NotEqual(baseline, styled);
        }

        [Fact]
        public async Task NativeImporter_PreservesStyledTableCellRuns() {
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"deck-table-style\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"capabilities\":{\"canDownload\":true}}"));
                const string slides = "{\"presentationId\":\"deck-table-style\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"table-1\",\"size\":{\"width\":{\"magnitude\":300,\"unit\":\"PT\"},\"height\":{\"magnitude\":100,\"unit\":\"PT\"}},\"table\":{\"rows\":1,\"columns\":1,\"tableRows\":[{\"tableCells\":[{\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Styled \",\"style\":{\"bold\":true,\"smallCaps\":true}}},{\"textRun\":{\"content\":\"cell\\n\",\"style\":{\"italic\":true,\"underline\":true,\"baselineOffset\":\"SUBSCRIPT\"}}}]}}]}]}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync("deck-table-style", Session(httpClient), new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });
            using (imported.Document) {
                IReadOnlyList<PowerPointTextRun> runs = imported.Document.Slides.Single().Tables.Single().GetCell(0, 0).Runs;
                Assert.Collection(runs,
                    run => {
                        Assert.Equal("Styled ", run.Text);
                        Assert.True(run.Bold);
                        Assert.Equal(PowerPointCapitalization.SmallCaps, run.Capitalization);
                    },
                    run => {
                        Assert.Equal("cell", run.Text);
                        Assert.True(run.Italic);
                        Assert.True(run.Underline);
                        Assert.True(run.BaselinePercent < 0);
                    });
            }
        }

        [Fact]
        public async Task NativeImporter_PreservesParagraphBoundariesAndRunStylesInShapesAndTableCells() {
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"deck-paragraphs\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"capabilities\":{\"canDownload\":true}}"));
                const string slides = "{\"presentationId\":\"deck-paragraphs\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"shape-1\",\"size\":{\"width\":{\"magnitude\":240,\"unit\":\"PT\"},\"height\":{\"magnitude\":80,\"unit\":\"PT\"}},\"shape\":{\"shapeType\":\"TEXT_BOX\",\"text\":{\"textElements\":[{\"paragraphMarker\":{}},{\"textRun\":{\"content\":\"Shape first\\n\",\"style\":{\"bold\":true}}},{\"paragraphMarker\":{}},{\"textRun\":{\"content\":\"Shape second\\n\",\"style\":{\"italic\":true}}}]}}},{\"objectId\":\"table-1\",\"size\":{\"width\":{\"magnitude\":300,\"unit\":\"PT\"},\"height\":{\"magnitude\":100,\"unit\":\"PT\"}},\"table\":{\"rows\":1,\"columns\":1,\"tableRows\":[{\"tableCells\":[{\"text\":{\"textElements\":[{\"paragraphMarker\":{}},{\"textRun\":{\"content\":\"Cell first\\n\",\"style\":{\"underline\":true}}},{\"paragraphMarker\":{}},{\"textRun\":{\"content\":\"Cell second\\n\",\"style\":{\"strikethrough\":true}}}]}}]}]}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync("deck-paragraphs", Session(httpClient), new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });
            using (imported.Document) {
                IReadOnlyList<PowerPointParagraph> shapeParagraphs = imported.Document.Slides.Single().TextBoxes.Single().Paragraphs;
                Assert.Equal(new[] { "Shape first", "Shape second" }, shapeParagraphs.Select(paragraph => paragraph.Text));
                Assert.True(shapeParagraphs[0].Runs.Single().Bold);
                Assert.True(shapeParagraphs[1].Runs.Single().Italic);

                IReadOnlyList<PowerPointParagraph> cellParagraphs = imported.Document.Slides.Single().Tables.Single().GetCell(0, 0).Paragraphs;
                Assert.Equal(new[] { "Cell first", "Cell second" }, cellParagraphs.Select(paragraph => paragraph.Text));
                Assert.True(cellParagraphs[0].Runs.Single().Underline);
                Assert.True(cellParagraphs[1].Runs.Single().Strikethrough);
            }
        }

        [Fact]
        public void DiffPlanner_HashesEveryTextRunBoundaryAndSynchronizedStyle() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointParagraph paragraph = presentation.AddSlide()
                .AddTextBox("First")
                .Paragraphs.Single();
            PowerPointTextRun second = paragraph.AddText("Second");
            string baseline = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));

            second.Capitalization = PowerPointCapitalization.SmallCaps;
            second.BaselinePercent = 30D;
            string styled = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));

            Assert.NotEqual(baseline, styled);
        }

        [Fact]
        public void DiffPlanner_UsesGoogleProjectedValuesAndIncludesTableRuns() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextRun textRun = slide.AddTextBox("mixed").Paragraphs.Single().Runs.Single();
            textRun.Capitalization = PowerPointCapitalization.AllCaps;
            textRun.BaselinePercent = 80D;
            textRun.FontSize = global::OfficeIMO.OfficeLength.Points(12.75D);
            string projected = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation));

            textRun.Text = "MIXED";
            textRun.Capitalization = null;
            textRun.BaselinePercent = 30D;
            textRun.FontSize = global::OfficeIMO.OfficeLength.Points(13);
            Assert.Equal(projected, ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(presentation)));

            using PowerPointDocument tablePresentation = PowerPointDocument.Create();
            PowerPointTextRun tableRun = tablePresentation.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(10), Top = global::OfficeIMO.OfficeLength.Points(80), Width = global::OfficeIMO.OfficeLength.Points(200), Height = global::OfficeIMO.OfficeLength.Points(50) }).GetCell(0, 0).Runs.Single();
            tableRun.Text = "Cell";
            string tableBaseline = ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(tablePresentation));
            tableRun.Strikethrough = true;
            Assert.NotEqual(tableBaseline, ElementHash(GoogleSlidesDiffPlanner.CreateCheckpoint(tablePresentation)));
        }

        [Fact]
        public async Task DiffPlanner_ReportsDriveVersionChanges() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Same");
            GoogleSlidesSyncCheckpoint checkpoint = GoogleSlidesDiffPlanner.CreateCheckpoint(presentation, revisionId: "revision-1", driveVersion: 4);
            using var httpClient = new HttpClient(new DelegateHandler(request => {
                if (request.RequestUri!.Host == "www.googleapis.com") return Task.FromResult(Json("{\"id\":\"deck-diff\",\"name\":\"Diff\",\"mimeType\":\"application/vnd.google-apps.presentation\",\"version\":5,\"capabilities\":{\"canDownload\":true}}"));
                const string slides = "{\"presentationId\":\"deck-diff\",\"revisionId\":\"revision-1\",\"slides\":[{\"objectId\":\"slide-1\",\"pageElements\":[{\"objectId\":\"text-1\",\"size\":{\"width\":{\"magnitude\":100,\"unit\":\"PT\"},\"height\":{\"magnitude\":40,\"unit\":\"PT\"}},\"shape\":{\"shapeType\":\"TEXT_BOX\",\"text\":{\"textElements\":[{\"textRun\":{\"content\":\"Same\"}}]}}}]}]}";
                return Task.FromResult(Json(slides));
            }));

            GoogleSlidesDiffPlan plan = await GoogleSlidesDiffPlanner.BuildAsync(presentation, "deck-diff", Session(httpClient), checkpoint);

            Assert.Contains(plan.Items, item => item.Kind == GoogleWorkspaceDiffKind.RemoteChange && item.Path == "presentation/driveVersion");
        }

        [Fact]
        public void SupportCatalog_IsExplicitAboutRasterAndDriveFallbacks() {
            Assert.Contains(GoogleSlidesFeatureSupportCatalog.Features, row => row.Feature == "Charts and SmartArt" && row.Export == GoogleSlidesFeatureSupportLevel.Rasterized);
            Assert.Contains(GoogleSlidesFeatureSupportCatalog.Features, row => row.Feature == "Pictures" && row.Export == GoogleSlidesFeatureSupportLevel.Partial);
            Assert.Contains(GoogleSlidesFeatureSupportCatalog.Features, row => row.Import == GoogleSlidesFeatureSupportLevel.DriveFallback);
        }

        private static GoogleWorkspaceSession Session(HttpClient client, string? quotaUser = null) {
            var options = new GoogleWorkspaceSessionOptions {
                HttpClient = client,
                QuotaUser = quotaUser,
                ExpectedAccount = "test-account@example.invalid",
                OperationReceiptSink = _ => { },
            };
            options.OperationPolicyProvider = context => new GoogleWorkspaceOperationPolicy(
                options.ExpectedAccount!,
                context.RequiredScopes,
                context.Target,
                TestExpectedRevision(context),
                context.MaxRetryCount,
                context.MaxRetryElapsedTime,
                context.RateLimitPolicy,
                RequiresAcceptedLoss(context)
                    ? GoogleWorkspaceDataLossDecision.AcceptSpecifiedLoss
                    : GoogleWorkspaceDataLossDecision.RejectPotentialLoss,
                RequiresAcceptedLoss(context) ? "test fixture operation without a conditional revision" : null);
            return new GoogleWorkspaceSession(VerifiedCredentialSource(options.ExpectedAccount!), options);
        }
        private static IGoogleWorkspaceCredentialSource VerifiedCredentialSource(string account) =>
            new DelegateGoogleWorkspaceCredentialSource((scopes, _) => Task.FromResult(
                GoogleWorkspaceAccessToken.FromVerifiedCredential("token", DateTimeOffset.UtcNow.AddMinutes(30),
                    new GoogleWorkspaceCredentialBinding(account, scopes))));
        private static string TestExpectedRevision(GoogleWorkspaceOperationContext context) =>
            context.RevisionPreconditionKind switch {
                GoogleWorkspaceRevisionPreconditionKind.ResourceAbsentCreate => GoogleWorkspaceOperationPolicy.ResourceAbsentForCreateRevision,
                GoogleWorkspaceRevisionPreconditionKind.PayloadRevision => context.AdapterExpectedRevision!,
                GoogleWorkspaceRevisionPreconditionKind.ResumableSessionState => context.AdapterExpectedRevision!,
                GoogleWorkspaceRevisionPreconditionKind.Unavailable => GoogleWorkspaceOperationPolicy.ExplicitlyUnversionedRevision("test fixture operation"),
                _ => "\"test-etag\"",
            };
        private static bool RequiresAcceptedLoss(GoogleWorkspaceOperationContext context) =>
            context.PotentialDataLoss
            || context.RevisionPreconditionKind == GoogleWorkspaceRevisionPreconditionKind.Unavailable;
        private static HttpResponseMessage Json(string value) => new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(value, Encoding.UTF8, "application/json") };
        private static string ElementHash(GoogleSlidesSyncCheckpoint checkpoint) =>
            Assert.Single(checkpoint.ContentHashes, pair => pair.Key.Contains("/element/", StringComparison.Ordinal)).Value;
        private sealed class DelegateHandler : HttpMessageHandler {
            private readonly Func<HttpRequestMessage, Task<HttpResponseMessage>> _handler;
            public DelegateHandler(Func<HttpRequestMessage, Task<HttpResponseMessage>> handler) { _handler = handler; }
            protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) => _handler(request);
        }
    }
}
