using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        private static string RichTextFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "RichTextPowerPoint.ppt");
        [Fact]
        public void NeutralReader_DecodesMicrosoftCharacterRuns() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(RichTextFixturePath);
            LegacyPptShape shape = Assert.Single(Assert.Single(legacy.Slides).Shapes,
                item => item.Text.Contains("Bold red", StringComparison.Ordinal));
            LegacyPptTextBody textBody = shape.TextBody;

            Assert.False(textBody.IsStyleTruncated);
            Assert.Equal("Bold red | Italic green | Underlined blue\nRegular second paragraph",
                textBody.Text);
            Assert.True(textBody.HasParagraphFormatting);
            Assert.False(textBody.HasUnprojectedParagraphFormatting);
            LegacyPptParagraphRun paragraphRun = Assert.Single(textBody.ParagraphRuns);
            Assert.Equal(0, paragraphRun.Start);
            Assert.Equal(textBody.Text.Length, paragraphRun.Length);
            Assert.Equal((ushort)0, paragraphRun.IndentLevel);
            Assert.True(paragraphRun.CharacterWrap);
            Assert.Null(paragraphRun.WordWrap);
            Assert.True(paragraphRun.Overflow);
            Assert.False(paragraphRun.HasUnprojectedFormatting);
            Assert.False(textBody.HasUnprojectedCharacterFormatting);
            LegacyPptFont arial = Assert.Single(legacy.Fonts,
                font => font.Index == 1 && font.Typeface == "Arial");
            Assert.True(arial.IsTrueType);
            Assert.False(arial.HasEmbeddedData);
            Assert.Equal(legacy.Fonts.Count, legacy.CreateImportReport().FontCount);
            Assert.Equal(0, legacy.CreateImportReport().EmbeddedFontCount);
            Assert.Equal(0, legacy.CreateImportReport().TextRulerCount);
            Assert.Equal(8, legacy.CreateImportReport().MasterTextStyleCount);
            Assert.Equal(32, legacy.CreateImportReport().MasterTextStyleLevelCount);
            Assert.Collection(textBody.CharacterRuns,
                run => AssertRun(run, "Bold red", 0, bold: true, size: 32, color: "C00000"),
                run => AssertRun(run, " | ", 8, size: 24, color: "222222"),
                run => AssertRun(run, "Italic green", 11, italic: true, size: 26, color: "008000"),
                run => AssertRun(run, " | ", 23, size: 24, color: "222222"),
                run => AssertRun(run, "Underlined blue\n", 26, underline: true, size: 22,
                    color: "0000C0"),
                run => AssertRun(run, "Regular second paragraph", 42, size: 20, color: "333333"));
            Assert.All(textBody.CharacterRuns, run => {
                Assert.Equal((ushort)1, run.FontIndex);
                Assert.Equal("Arial", run.Typeface);
                Assert.False(run.HasUnprojectedFormatting);
            });
            Assert.DoesNotContain(legacy.Diagnostics,
                diagnostic => diagnostic.Code == "ppt-text-paragraph-partial");
            Assert.DoesNotContain(legacy.Diagnostics,
                diagnostic => diagnostic.Code == "ppt-text-character-partial");
            LegacyPptMaster master = Assert.Single(legacy.Masters);
            Assert.Equal(8, master.TextMasterStyles.Count);
            Assert.All(master.TextMasterStyles, style => Assert.False(style.IsTruncated));
            LegacyPptTextMasterStyle titleStyle = Assert.Single(master.TextMasterStyles,
                style => style.TextType == LegacyPptTextType.Title);
            LegacyPptTextMasterStyleLevel titleLevel = Assert.Single(titleStyle.Levels);
            Assert.Equal((short)44, titleLevel.CharacterProperties.FontSizePoints);
            Assert.Equal("Calibri Light", titleLevel.CharacterProperties.Typeface);
            Assert.DoesNotContain(legacy.Diagnostics,
                diagnostic => diagnostic.Code == "PPT-TEXT-MASTER-STYLE-PRESERVE-ONLY"
                    || diagnostic.Code == "ppt-text-master-style-truncated"
                    || diagnostic.Code == "ppt-text-master-style-partial");
            Assert.DoesNotContain(legacy.Diagnostics,
                diagnostic => diagnostic.Code == "ppt-text-style-truncated");
        }

        [Fact]
        public void NormalLoad_ProjectsMicrosoftCharacterRunsAndPreservesBinaryExactly() {
            byte[] source = File.ReadAllBytes(RichTextFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(RichTextFixturePath);
            P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(Assert.Single(
                Assert.Single(presentation.Slides).TextBoxes));
            A.Paragraph[] paragraphs = shape.TextBody!.Elements<A.Paragraph>().ToArray();
            var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(presentation.Slides[0]));
            var slideMaster = new P.SlideMaster(Encoding.UTF8.GetString(master.Root.OuterXml()));
            A.Level1ParagraphProperties nativeTitle = Assert.IsType<A.Level1ParagraphProperties>(
                slideMaster.TextStyles!.TitleStyle!.FirstChild);
            Assert.Equal(0, nativeTitle.LeftMargin!.Value);
            Assert.Equal(0, nativeTitle.Indent!.Value);
            Assert.Equal(A.TextAlignmentTypeValues.Left, nativeTitle.Alignment!.Value);
            A.DefaultRunProperties nativeTitleRun = nativeTitle.GetFirstChild<A.DefaultRunProperties>()!;
            Assert.Equal(4400, nativeTitleRun.FontSize!.Value);
            Assert.Equal("Calibri Light", nativeTitleRun.GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            A.Level1ParagraphProperties nativeBody = Assert.IsType<A.Level1ParagraphProperties>(
                slideMaster.TextStyles.BodyStyle!.FirstChild);
            Assert.Equal(228600, nativeBody.LeftMargin!.Value);
            Assert.Equal(0, nativeBody.Indent!.Value);
            Assert.Equal(2800, nativeBody.GetFirstChild<A.DefaultRunProperties>()!.FontSize!.Value);

            Assert.Equal(2, paragraphs.Length);
            A.Run[] firstParagraph = paragraphs[0].Elements<A.Run>().ToArray();
            Assert.Equal(5, firstParagraph.Length);
            Assert.True(paragraphs[0].ParagraphProperties!.EastAsianLineBreak!.Value);
            Assert.True(paragraphs[0].ParagraphProperties.Height!.Value);
            Assert.True(paragraphs[1].ParagraphProperties!.EastAsianLineBreak!.Value);
            Assert.True(paragraphs[1].ParagraphProperties.Height!.Value);
            Assert.Equal("Bold red", firstParagraph[0].Text!.Text);
            Assert.True(firstParagraph[0].RunProperties!.Bold!.Value);
            Assert.Equal(3200, firstParagraph[0].RunProperties.FontSize!.Value);
            Assert.Equal("C00000", GetRunColor(firstParagraph[0]));
            Assert.Equal("Arial", firstParagraph[0].RunProperties
                .GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            Assert.True(firstParagraph[2].RunProperties!.Italic!.Value);
            Assert.Equal(2600, firstParagraph[2].RunProperties.FontSize!.Value);
            Assert.Equal("008000", GetRunColor(firstParagraph[2]));
            Assert.Equal("Arial", firstParagraph[2].RunProperties
                .GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            Assert.Equal(A.TextUnderlineValues.Single,
                firstParagraph[4].RunProperties!.Underline!.Value);
            Assert.Equal(2200, firstParagraph[4].RunProperties.FontSize!.Value);
            Assert.Equal("0000C0", GetRunColor(firstParagraph[4]));
            Assert.Equal("Arial", firstParagraph[4].RunProperties
                .GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            A.Run secondParagraph = Assert.Single(paragraphs[1].Elements<A.Run>());
            Assert.Equal("Regular second paragraph", secondParagraph.Text!.Text);
            Assert.Equal(2000, secondParagraph.RunProperties!.FontSize!.Value);
            Assert.Equal("333333", GetRunColor(secondParagraph));
            Assert.Equal("Arial", secondParagraph.RunProperties
                .GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(source, presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_AuthorsShapeRichTextParagraphsBulletsAndFonts() {
            byte[] bytes;
            using (PowerPointDocument presentation = PowerPointDocument
                       .Create()) {
                PowerPointTextBox textBox = presentation.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(360),global::OfficeIMO.OfficeLength.Points(180));
                P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
                var firstProperties = new A.ParagraphProperties(
                    new A.LineSpacing(
                        new A.SpacingPercent { Val = 125000 }),
                    new A.SpaceBefore(
                        new A.SpacingPoints { Val = 1250 }),
                    new A.BulletColor(
                        new A.RgbColorModelHex { Val = "123456" }),
                    new A.BulletSizePercentage { Val = 120000 },
                    new A.BulletFont { Typeface = "OfficeIMO Bullet" },
                    new A.CharacterBullet { Char = "•" },
                    new A.TabStopList(new A.TabStop {
                        Position = 476250,
                        Alignment = A.TextTabAlignmentValues.Decimal
                    })) {
                    Level = 1,
                    Alignment = A.TextAlignmentTypeValues.Center,
                    LeftMargin = 317500,
                    Indent = -158750,
                    DefaultTabSize = 635000,
                    FontAlignment = A.TextFontAlignmentValues.Center,
                    RightToLeft = true,
                    EastAsianLineBreak = true,
                    LatinLineBreak = false,
                    Height = true
                };
                var bold = new A.Run(
                    new A.RunProperties(
                        new A.SolidFill(
                            new A.RgbColorModelHex { Val = "C00000" }),
                        new A.LatinFont { Typeface = "OfficeIMO Latin" }) {
                        Bold = true,
                        FontSize = 3200,
                        Baseline = 10000
                    },
                    new A.Text("Bold red"));
                var italic = new A.Run(
                    new A.RunProperties(
                        new A.SolidFill(
                            new A.SchemeColor {
                                Val = A.SchemeColorValues.Accent1
                            }),
                        new A.LatinFont { Typeface = "OfficeIMO Latin" }) {
                        Italic = true,
                        FontSize = 2400
                    },
                    new A.Text(" italic"));
                var first = new A.Paragraph(firstProperties, bold, italic,
                    new A.EndParagraphRunProperties { FontSize = 2000 });
                var second = new A.Paragraph(
                    new A.ParagraphProperties {
                        Alignment = A.TextAlignmentTypeValues.Right
                    },
                    new A.Run(
                        new A.RunProperties(
                            new A.SolidFill(
                                new A.RgbColorModelHex { Val = "333333" }),
                            new A.LatinFont {
                                Typeface = "OfficeIMO Latin"
                            }) {
                            Underline = A.TextUnderlineValues.Single,
                            FontSize = 2000
                        },
                        new A.Text("Second paragraph")));
                shape.TextBody = new P.TextBody(new A.BodyProperties(),
                    new A.ListStyle(), first, second);
                PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);

                LegacyPptWritePreflightReport preflight = presentation
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            LegacyPptShape binaryShape = Assert.Single(
                Assert.Single(binary.Slides).Shapes,
                candidate => candidate.Text.StartsWith("Bold red",
                    StringComparison.Ordinal));
            Assert.Equal("Bold red italic\nSecond paragraph",
                binaryShape.TextBody.Text);
            Assert.False(binaryShape.TextBody.IsStyleTruncated,
                string.Join(Environment.NewLine, binary.Diagnostics));
            Assert.False(binaryShape.TextBody
                .HasUnprojectedCharacterFormatting);
            Assert.False(binaryShape.TextBody
                .HasUnprojectedParagraphFormatting);
            Assert.Equal(2, binaryShape.TextBody.ParagraphRuns.Count);
            LegacyPptParagraphRun firstParagraph = binaryShape.TextBody
                .ParagraphRuns[0];
            Assert.Equal((ushort)1, firstParagraph.IndentLevel);
            Assert.True(firstParagraph.HasBullet);
            Assert.Equal('•', firstParagraph.BulletCharacter);
            Assert.Equal("OfficeIMO Bullet",
                firstParagraph.BulletTypeface);
            Assert.Equal((short)120, firstParagraph.BulletSize);
            Assert.Equal("123456", firstParagraph.BulletColor);
            Assert.Equal(LegacyPptTextAlignment.Center,
                firstParagraph.Alignment);
            LegacyPptTextRuler ruler = Assert.IsType<LegacyPptTextRuler>(
                binaryShape.TextBody.Ruler);
            LegacyPptTextRulerLevel rulerLevel = Assert.Single(
                ruler.Levels, level => level.Level == 1);
            Assert.Equal((short)200, rulerLevel.LeftMargin);
            Assert.Equal((short)-100, rulerLevel.Indent);
            Assert.Equal((short)400, ruler.DefaultTabSize);
            LegacyPptTabStop tab = Assert.Single(ruler.TabStops);
            Assert.Equal((short)300, tab.Position);
            Assert.Equal(LegacyPptTabAlignment.Decimal, tab.Alignment);
            Assert.Equal((short)125, firstParagraph.LineSpacing);
            Assert.Equal((short)-100, firstParagraph.SpaceBefore);
            Assert.Equal(LegacyPptTextDirection.RightToLeft,
                firstParagraph.TextDirection);
            Assert.Collection(binaryShape.TextBody.CharacterRuns,
                run => AssertRun(run, "Bold red", 0, bold: true,
                    size: 32, color: "C00000"),
                run => AssertRun(run, " italic", 8, italic: true,
                    size: 24,
                    color: binary.Masters[0].ColorScheme.Accent1),
                run => AssertRun(run, "\n", 15, size: 20),
                run => AssertRun(run, "Second paragraph", 16,
                    underline: true, size: 20, color: "333333"));
            Assert.All(binaryShape.TextBody.CharacterRuns.Where(run =>
                    run.Text != "\n"),
                run => Assert.Equal("OfficeIMO Latin", run.Typeface));
            Assert.All(new[] { "OfficeIMO Bullet", "OfficeIMO Latin" },
                typeface => Assert.Contains(binary.Fonts,
                    font => font.Typeface == typeface));

            using var stream = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(stream);
            P.Shape projected = PowerPointPackageFixture.ReadShapeMarkup(Assert.Single(
                reopened.Slides[0].TextBoxes));
            A.Paragraph[] paragraphs = projected.TextBody!
                .Elements<A.Paragraph>().ToArray();
            Assert.Equal(2, paragraphs.Length);
            Assert.Equal(1,
                paragraphs[0].ParagraphProperties!.Level!.Value);
            Assert.Equal("OfficeIMO Bullet", paragraphs[0]
                .ParagraphProperties!.GetFirstChild<A.BulletFont>()!
                .Typeface!.Value);
            Assert.True(paragraphs[0].Elements<A.Run>().First()
                .RunProperties!.Bold!.Value);
            Assert.Equal(A.TextUnderlineValues.Single,
                paragraphs[1].Elements<A.Run>().Single()
                    .RunProperties!.Underline!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_ReportsOutOfRangeRichTextLevelBeforeBuildingRuler() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointTextBox textBox = presentation.AddSlide(PowerPointSlideLayoutType.Blank)
                .AddTextBox("Unsafe level",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(120));
            P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
            A.Paragraph paragraph = Assert.Single(shape.TextBody!.Elements<A.Paragraph>());
            paragraph.ParagraphProperties ??= new A.ParagraphProperties();
            paragraph.ParagraphProperties.Level = 32767;
            paragraph.ParagraphProperties.LeftMargin = 0;
            PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);

            LegacyPptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding => finding.Code == "ppt-write-rich-text");
        }

        [Fact]
        public void NativeWriter_AuthorsTextFrameMarginsWrappingAnchorDirectionAndAutoFit() {
            byte[] bytes;
            using (PowerPointDocument presentation = PowerPointDocument
                       .Create()) {
                PowerPointTextBox textBox = presentation.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Text frame",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(120))
                    .SetTextMargins(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(2));
                textBox.TextVerticalAlignment =
                    PowerPointTextVerticalAlignment.Center;
                textBox.TextDirection = PowerPointTextDirection.Vertical270;
                textBox.TextAutoFit = PowerPointTextAutoFit.Shape;
                SetFixtureBodyFlags(textBox, "none", true);

                LegacyPptWritePreflightReport preflight = presentation
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            LegacyPptShape binaryShape = Assert.Single(
                Assert.Single(binary.Slides).Shapes,
                shape => shape.Text == "Text frame");
            LegacyPptTextFrameProperties frame = binaryShape.TextFrame;
            Assert.Equal(101600, frame.LeftInsetEmus);
            Assert.Equal(50800, frame.TopInsetEmus);
            Assert.Equal(76200, frame.RightInsetEmus);
            Assert.Equal(25400, frame.BottomInsetEmus);
            Assert.Equal(2U, frame.WrapMode);
            Assert.Equal(4U, frame.AnchorMode);
            Assert.Equal(2U, frame.TextFlow);
            Assert.Equal(false, frame.AutoTextMargin);
            Assert.Equal(true, frame.FitShapeToText);

            using var stream = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(stream);
            PowerPointTextBox projected = Assert.Single(
                reopened.Slides[0].TextBoxes,
                textBox => textBox.Text == "Text frame");
            Assert.Equal(8D, projected.TextMarginLeft?.ToPoints());
            Assert.Equal(4D, projected.TextMarginTop?.ToPoints());
            Assert.Equal(6D, projected.TextMarginRight?.ToPoints());
            Assert.Equal(2D, projected.TextMarginBottom?.ToPoints());
            Assert.Equal(PowerPointTextVerticalAlignment.Center,
                projected.TextVerticalAlignment);
            Assert.Equal(PowerPointTextDirection.Vertical270,
                projected.TextDirection);
            Assert.Equal(PowerPointTextAutoFit.Shape,
                projected.TextAutoFit);
            A.BodyProperties projectedBody = PowerPointPackageFixture.ReadShapeMarkup(
                projected).TextBody!.BodyProperties!;
            Assert.Equal(A.TextWrappingValues.None,
                projectedBody.Wrap!.Value);
            Assert.True(projectedBody.AnchorCenter!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedTextFrameEdit_UsesIncrementalOfficeArtRewrite() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointTextBox textBox = source.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Editable frame",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(120))
                    .SetTextMargins(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(4), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(2));
                textBox.TextVerticalAlignment =
                    PowerPointTextVerticalAlignment.Center;
                textBox.TextDirection = PowerPointTextDirection.Vertical270;
                textBox.TextAutoFit = PowerPointTextAutoFit.Shape;
                SetFixtureBodyFlags(textBox, "none", true);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                PowerPointTextBox textBox = Assert.Single(
                    imported.Slides[0].TextBoxes,
                    candidate => candidate.Text == "Editable frame");
                LegacyPptShapeProjection projection = Assert.Single(
                    imported.LegacyPptProjectionMap!.Slides[0].Shapes,
                    candidate => candidate.OpenXmlShapeId == textBox.Id);
                Assert.True(projection.CanEditTextFrame);
                using (LegacyPptPackageView view = LegacyPptPackageView.Capture(imported)) {
                    Assert.True(projection.TextFrameMatches(
                        LegacyPptProjectedShape.Resolve(view, textBox)));
                }
                textBox.SetTextMargins(global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(11));
                textBox.TextVerticalAlignment =
                    PowerPointTextVerticalAlignment.Bottom;
                textBox.TextDirection = PowerPointTextDirection.Vertical;
                textBox.TextAutoFit = PowerPointTextAutoFit.None;
                SetFixtureBodyFlags(textBox, "square", false);
                Assert.True(LegacyPptWriter.TryReadTextFrameForWrite(
                    textBox, out _, out string? frameReason), frameReason);
                using (LegacyPptPackageView view = LegacyPptPackageView.Capture(imported)) {
                    Assert.False(projection.TextFrameMatches(
                        LegacyPptProjectedShape.Resolve(view, textBox)));
                }

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                savedBytes);
            LegacyPptShape savedShape = Assert.Single(
                Assert.Single(saved.Slides).Shapes,
                shape => shape.Text == "Editable frame");
            LegacyPptTextFrameProperties frame = savedShape.TextFrame;
            Assert.Equal(63500, frame.LeftInsetEmus);
            Assert.Equal(88900, frame.TopInsetEmus);
            Assert.Equal(114300, frame.RightInsetEmus);
            Assert.Equal(139700, frame.BottomInsetEmus);
            Assert.Equal(0U, frame.WrapMode);
            Assert.Equal(2U, frame.AnchorMode);
            Assert.Equal(1U, frame.TextFlow);
            Assert.Equal(false, frame.AutoTextMargin);
            Assert.Equal(false, frame.FitShapeToText);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(reopenedInput);
            PowerPointTextBox projected = Assert.Single(
                reopened.Slides[0].TextBoxes,
                textBox => textBox.Text == "Editable frame");
            Assert.Equal(5D, projected.TextMarginLeft?.ToPoints());
            Assert.Equal(7D, projected.TextMarginTop?.ToPoints());
            Assert.Equal(9D, projected.TextMarginRight?.ToPoints());
            Assert.Equal(11D, projected.TextMarginBottom?.ToPoints());
            Assert.Equal(PowerPointTextVerticalAlignment.Bottom,
                projected.TextVerticalAlignment);
            Assert.Equal(PowerPointTextDirection.Vertical,
                projected.TextDirection);
            Assert.Equal(PowerPointTextAutoFit.None,
                projected.TextAutoFit);
            A.BodyProperties projectedBody = PowerPointPackageFixture.ReadShapeMarkup(
                projected).TextBody!.BodyProperties!;
            Assert.Equal(A.TextWrappingValues.Square,
                projectedBody.Wrap!.Value);
            Assert.False(projectedBody.AnchorCenter?.Value ?? false);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedPresentation_AppendedSlideAuthorsRichTextAndFonts() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Existing slide");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                PowerPointTextBox textBox = imported.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddTextBox(string.Empty,global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(320),global::OfficeIMO.OfficeLength.Points(120));
                P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
                shape.TextBody = new P.TextBody(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.ParagraphProperties(
                            new A.CharacterBullet { Char = "•" }) {
                            Alignment = A.TextAlignmentTypeValues.Center
                        },
                        new A.Run(
                            new A.RunProperties(
                                new A.LatinFont {
                                    Typeface = "OfficeIMO Appended"
                                }) {
                                Bold = true,
                                FontSize = 2600
                            },
                            new A.Text("Appended rich text"))));
                PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.False(preflight.CanWrite);
                Assert.Contains(preflight.Findings, finding =>
                    finding.Code == "ppt-write-import-loss");
                Assert.Throws<NotSupportedException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                savedBytes);
            LegacyPptShape savedShape = Assert.Single(saved.Slides[1].Shapes,
                shape => shape.Text == "Appended rich text");
            LegacyPptCharacterRun savedRun = Assert.Single(
                savedShape.TextBody.CharacterRuns,
                run => run.Text == "Appended rich text");
            Assert.True(savedRun.Bold);
            Assert.Equal((short)26, savedRun.FontSizePoints);
            Assert.Equal("OfficeIMO Appended", savedRun.Typeface);
            LegacyPptParagraphRun paragraph = Assert.Single(
                savedShape.TextBody.ParagraphRuns);
            Assert.True(paragraph.HasBullet);
            Assert.Equal('•', paragraph.BulletCharacter);
            Assert.Equal(LegacyPptTextAlignment.Center,
                paragraph.Alignment);
            Assert.Contains(saved.Fonts,
                font => font.Typeface == "OfficeIMO Appended");
            Assert.Single(saved.Package.UserEdits);
            Assert.False(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(reopenedInput);
            P.Shape reopenedShape = PowerPointPackageFixture.ReadShapeMarkup(Assert.Single(
                reopened.Slides[1].TextBoxes,
                candidate => candidate.Text == "Appended rich text"));
            A.Run reopenedRun = Assert.Single(reopenedShape.TextBody!
                .Descendants<A.Run>());
            Assert.True(reopenedRun.RunProperties!.Bold!.Value);
            Assert.Equal("OfficeIMO Appended", reopenedRun.RunProperties
                .GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedRichTextGeometryEdit_PreservesCharacterRuns() {
            LegacyPptDocument original = LegacyPptDocument.Load(RichTextFixturePath);
            LegacyPptShape originalShape = Assert.Single(Assert.Single(original.Slides).Shapes,
                shape => shape.Text.Contains("Bold red", StringComparison.Ordinal));
            using PowerPointDocument presentation = PowerPointDocument.Load(RichTextFixturePath);
            PowerPointTextBox textBox = Assert.Single(presentation.Slides[0].TextBoxes);

            textBox.Left+= OfficeIMO.OfficeLength.Emus(15875);

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedShape = Assert.Single(Assert.Single(saved.Slides).Shapes,
                shape => shape.Text.Contains("Bold red", StringComparison.Ordinal));
            Assert.Equal(originalShape.Bounds.Left + 10, savedShape.Bounds.Left);
            Assert.Equal(originalShape.TextBody.CharacterRuns.Select(DescribeRun),
                savedShape.TextBody.CharacterRuns.Select(DescribeRun));
            Assert.Equal(original.Package.UserEdits.Count + 1, saved.Package.UserEdits.Count);
        }

        [Fact]
        public void ImportedRichTextFormattingAndLengthEdit_UsesIncrementalStyleRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                RichTextFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(RichTextFixturePath);
            PowerPointTextBox textBox = Assert.Single(presentation.Slides[0].TextBoxes);
            P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(textBox);
            A.Run first = shape.TextBody!.Descendants<A.Run>().First();
            first.RunProperties!.Bold = false;
            first.RunProperties.FontSize = 3000;
            first.RunProperties.RemoveAllChildren<A.LatinFont>();
            first.RunProperties.Append(new A.LatinFont {
                Typeface = "OfficeIMO Edited"
            });
            first.Text!.Text += "!";
            shape.TextBody.Elements<A.Paragraph>().First()
                .ParagraphProperties!.Alignment =
                A.TextAlignmentTypeValues.Right;

            PowerPointPackageFixture.WriteShapeMarkup(textBox, shape);

            LegacyPptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();

            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedShape = Assert.Single(
                Assert.Single(saved.Slides).Shapes,
                candidate => candidate.Text.StartsWith("Bold red!",
                    StringComparison.Ordinal));
            LegacyPptCharacterRun savedFirst = savedShape.TextBody
                .CharacterRuns[0];
            Assert.False(savedFirst.Bold);
            Assert.Equal((short)30, savedFirst.FontSizePoints);
            Assert.Equal("OfficeIMO Edited", savedFirst.Typeface);
            Assert.Equal(LegacyPptTextAlignment.Right,
                savedShape.TextBody.ParagraphRuns[0].Alignment);
            LegacyPptTextLanguageRun savedLanguage = Assert.Single(
                savedShape.TextBody.LanguageRuns);
            Assert.Equal((ushort)0, savedLanguage.LanguageId);
            Assert.Equal((ushort)0,
                savedLanguage.AlternativeLanguageId);
            Assert.False(savedLanguage.HasUnprojectedInformation);
            Assert.Contains(saved.Fonts,
                font => font.Typeface == "OfficeIMO Edited");
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedMasterTextStyleEdit_UsesIncrementalRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                RichTextFixturePath);
            using PowerPointDocument presentation =
                PowerPointDocument.Load(RichTextFixturePath);
            var master = PowerPointPackageFixture.MasterPart(PowerPointPackageFixture.LayoutPart(presentation.Slides[0]));
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            var defaults = master.Root.Child(p, "txStyles").Child(p, "titleStyle").Child(a, "lvl1pPr").Child(a, "defRPr");
            Assert.True(defaults.Exists);
            defaults.SetInt32Attribute("sz", 4500);
            master.MarkEdited();

            LegacyPptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();

            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptTextMasterStyle savedTitle = Assert.Single(
                Assert.Single(saved.Masters).TextMasterStyles,
                style => style.TextType == LegacyPptTextType.Title);
            Assert.Equal((short)45, Assert.Single(savedTitle.Levels)
                .CharacterProperties.FontSizePoints);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedTextRulerEdit_UsesIncrementalRulerRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                FixturePath);
            LegacyPptShape originalTitle = Assert.Single(
                Assert.Single(original.Slides).Shapes,
                candidate => candidate.Text
                    == "OfficeIMO PowerPoint Basics");
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointTextBox textBox = presentation.Slides[0].TextBoxes.Single(item =>
                item.Text == "OfficeIMO PowerPoint Basics");
            P.Shape title = PowerPointPackageFixture.ReadShapeMarkup(textBox);
            A.TabStop tab = title.TextBody!.Descendants<A.TabStop>().First();
            tab.Position = tab.Position!.Value + 15875;
            PowerPointPackageFixture.WriteShapeMarkup(textBox, title);

            LegacyPptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();

            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedTitle = Assert.Single(
                Assert.Single(saved.Slides).Shapes,
                candidate => candidate.Text
                    == "OfficeIMO PowerPoint Basics");
            Assert.Equal(originalTitle.TextBody.Ruler!.TabStops[0].Position
                    + 10,
                savedTitle.TextBody.Ruler!.TabStops[0].Position);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
        }


        private static void AssertRun(LegacyPptCharacterRun run, string text, int start,
            bool? bold = null, bool? italic = null, bool? underline = null,
            short? size = null, string? color = null) {
            Assert.Equal(text, run.Text);
            Assert.Equal(start, run.Start);
            Assert.Equal(text.Length, run.Length);
            Assert.Equal(bold, run.Bold);
            Assert.Equal(italic, run.Italic);
            Assert.Equal(underline, run.Underline);
            Assert.Equal(size, run.FontSizePoints);
            Assert.Equal(color, run.Color);
        }

        private static string? GetRunColor(A.Run run) => run.RunProperties?
            .GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value;

        private static string DescribeRun(LegacyPptCharacterRun run) => string.Join("|",
            run.Start, run.Length, run.Text, run.Bold, run.Italic, run.Underline,
            run.FontIndex, run.Typeface, run.FontSizePoints, run.Color, run.ColorSchemeIndex,
            run.BaselinePositionPercent);

        private static void SetFixtureBodyFlags(PowerPointTextBox box, string wrap, bool anchorCenter) {
            var body = box.BodyElement.Child(OfficeXmlNamespaces.DrawingML, "bodyPr");
            body.SetAttribute("wrap", wrap);
            body.SetBooleanAttribute("anchorCtr", anchorCenter);
            box.OwnerPartRef.MarkEdited();
        }

    }
}
