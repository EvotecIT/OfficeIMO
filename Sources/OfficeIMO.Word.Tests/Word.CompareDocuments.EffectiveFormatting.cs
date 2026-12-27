using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using Color = DocumentFormat.OpenXml.Wordprocessing.Color;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareRedlineCopiesThePictureReferencedByTheSourceTheme() {
            byte[] logo = File.ReadAllBytes(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
            string source = CreateEffectiveFormattingDocument("theme_picture_source", main => {
                ThemePart theme = main.ThemePart!;
                ImagePart picture = theme.AddImagePart(ImagePartType.Png);
                using (var stream = new MemoryStream(logo)) picture.FeedData(stream);
                var fills = theme.Theme!.ThemeElements!.FormatScheme!.FillStyleList!;
                fills.FirstChild!.Remove();
                fills.PrependChild(new A.BlipFill(new A.Blip { Embed = theme.GetIdOfPart(picture) },
                    new A.Stretch(new A.FillRectangle())));
                theme.Theme.Save();
            });
            string target = CreateEffectiveFormattingDocument("theme_picture_target", _ => { });
            string output = Path.Combine(_directoryWithFiles, "compare_theme_picture.docx");

            WordDocumentComparer.Compare(source, target, output);

            using var package = WordprocessingDocument.Open(output, false);
            ThemePart result = package.MainDocumentPart!.ThemePart!;
            A.Blip blip = Assert.Single(result.Theme!.Descendants<A.Blip>());
            var copied = Assert.IsType<ImagePart>(result.GetPartById(blip.Embed!.Value!));
            using var image = copied.GetStream(FileMode.Open, FileAccess.Read);
            using var bytes = new MemoryStream();
            image.CopyTo(bytes);
            Assert.Equal(logo, bytes.ToArray());
        }

        [Fact]
        public void CompareResolvesThemeColorsInEffectiveFormatting() {
            string accent1 = CreateEffectiveFormattingDocument("theme_color_accent1", main => SetFirstRunColor(main, new Color { ThemeColor = ThemeColorValues.Accent1 }));
            string accent1Hex;
            using (WordDocument document = WordDocument.Load(accent1)) {
                accent1Hex = document.Theme.GetColor(OfficeColorRole.Accent1)!.Value.ToRgbHex();
            }
            string literal = CreateEffectiveFormattingDocument("theme_color_literal", main => SetFirstRunColor(main, new Color { Val = accent1Hex }));
            string accent2 = CreateEffectiveFormattingDocument("theme_color_accent2", main => SetFirstRunColor(main, new Color { ThemeColor = ThemeColorValues.Accent2 }));

            // The theme colour and the colour it names are the same formatting; another theme colour is a change.
            Assert.False(HasRunFormattingFinding(accent1, literal));
            Assert.True(HasRunFormattingFinding(accent1, accent2));

            // text1 goes through the document's colour mapping.
            string text1 = CreateEffectiveFormattingDocument("theme_color_text1", main => SetFirstRunColor(main, new Color { ThemeColor = ThemeColorValues.Text1 }));
            string remapped = CreateEffectiveFormattingDocument("theme_color_text1_remapped", main => {
                SetFirstRunColor(main, new Color { ThemeColor = ThemeColorValues.Text1 });
                Settings settings = main.DocumentSettingsPart!.Settings!;
                settings.RemoveAllChildren<ColorSchemeMapping>();
                settings.Append(new ColorSchemeMapping { Text1 = ColorSchemeIndexValues.Light1, Background1 = ColorSchemeIndexValues.Dark1 });
                settings.Save();
            });
            Assert.True(HasRunFormattingFinding(text1, remapped));

            // Accent colours go through the mapping too.
            string accentRemapped = CreateEffectiveFormattingDocument("theme_color_accent1_remapped", main => {
                SetFirstRunColor(main, new Color { ThemeColor = ThemeColorValues.Accent1 });
                Settings settings = main.DocumentSettingsPart!.Settings!;
                settings.RemoveAllChildren<ColorSchemeMapping>();
                settings.Append(new ColorSchemeMapping { Accent1 = ColorSchemeIndexValues.Accent2 });
                settings.Save();
            });
            Assert.True(HasRunFormattingFinding(accent1, accentRemapped));

            // So are the hyperlink colours, which Word's mapping names hyperlink and followedHyperlink.
            foreach ((string name, ThemeColorValues theme, Action<ColorSchemeMapping> map) in new (string, ThemeColorValues, Action<ColorSchemeMapping>)[] {
                ("hyperlink", ThemeColorValues.Hyperlink, mapping => mapping.Hyperlink = ColorSchemeIndexValues.Accent2),
                ("followed", ThemeColorValues.FollowedHyperlink, mapping => mapping.FollowedHyperlink = ColorSchemeIndexValues.Accent1)
            }) {
                string plain = CreateEffectiveFormattingDocument($"theme_color_{name}", main => SetFirstRunColor(main, new Color { ThemeColor = theme }));
                string mapped = CreateEffectiveFormattingDocument($"theme_color_{name}_remapped", main => {
                    SetFirstRunColor(main, new Color { ThemeColor = theme });
                    Settings settings = main.DocumentSettingsPart!.Settings!;
                    settings.RemoveAllChildren<ColorSchemeMapping>();
                    var mapping = new ColorSchemeMapping();
                    map(mapping);
                    settings.Append(mapping);
                    settings.Save();
                });
                Assert.True(HasRunFormattingFinding(plain, mapped));
            }
        }

        [Fact]
        public void CompareReadsTheThemeAgainAfterItChanges() {
            string accent1Path = CreateEffectiveFormattingDocument("theme_reread_accent1", main => SetFirstRunColor(main, new Color { ThemeColor = ThemeColorValues.Accent1 }));
            using WordDocument accent1 = WordDocument.Load(accent1Path);
            string accent1Hex = accent1.Theme.GetColor(OfficeColorRole.Accent1)!.Value.ToRgbHex();
            using WordDocument literal = WordDocument.Load(CreateEffectiveFormattingDocument("theme_reread_literal", main => SetFirstRunColor(main, new Color { Val = accent1Hex })));
            Assert.DoesNotContain(WordDocumentComparer.Compare(accent1, literal).Findings, IsRunFormattingFinding);

            // The same open document with a different accent colour in its theme.
            WordPackageView package = WordPackageView.For(accent1);
            WordPartView theme = package.Main!.FirstPart(WordPackageView.ThemeRelationshipType)!;
            string markup = System.Text.Encoding.UTF8.GetString(theme.ReadBytes());
            string changed = markup.Replace("<a:accent1><a:srgbClr val=\"" + accent1Hex + "\"", "<a:accent1><a:srgbClr val=\"00B050\"");
            Assert.NotEqual(markup, changed);
            byte[] replacement = System.Text.Encoding.UTF8.GetBytes(changed);
            package.OwnedPackage.ReplacePart(theme.PartName, replacement, replacement.Length);

            Assert.Contains(WordDocumentComparer.Compare(accent1, literal).Findings, IsRunFormattingFinding);
        }

        [Fact]
        public void CompareResolvesThemeFontsInEffectiveFormatting() {
            string minor = CreateEffectiveFormattingDocument("theme_font_minor", main => SetFirstRunFonts(main, new RunFonts { AsciiTheme = ThemeFontValues.MinorHighAnsi, HighAnsiTheme = ThemeFontValues.MinorHighAnsi }));
            string minorFont;
            using (WordDocument document = WordDocument.Load(minor)) {
                minorFont = document.Theme.MinorFont!;
            }
            string literal = CreateEffectiveFormattingDocument("theme_font_literal", main => SetFirstRunFonts(main, new RunFonts { Ascii = minorFont, HighAnsi = minorFont }));
            string changedTheme = CreateEffectiveFormattingDocument("theme_font_changed_theme", main => {
                SetFirstRunFonts(main, new RunFonts { AsciiTheme = ThemeFontValues.MinorHighAnsi, HighAnsiTheme = ThemeFontValues.MinorHighAnsi });
                main.ThemePart!.Theme!.ThemeElements!.FontScheme!.MinorFont!.LatinFont!.Typeface = "Georgia";
                main.ThemePart.Theme.Save();
            });

            Assert.False(HasRunFormattingFinding(minor, literal));
            Assert.True(HasRunFormattingFinding(minor, changedTheme));

            // East Asian theme fonts without their own typeface come from the theme's font for the w:themeFontLang script.
            string japanese = CreateEffectiveFormattingDocument("theme_font_ja", main => SetEastAsianThemeLanguage(main, "ja-JP"));
            string japaneseAgain = CreateEffectiveFormattingDocument("theme_font_ja_again", main => SetEastAsianThemeLanguage(main, "ja-JP"));
            string chinese = CreateEffectiveFormattingDocument("theme_font_zh", main => SetEastAsianThemeLanguage(main, "zh-CN"));
            Assert.False(HasRunFormattingFinding(japanese, japaneseAgain));
            Assert.True(HasRunFormattingFinding(japanese, chinese));
        }

        [Theory]
        [InlineData(true, true)]
        [InlineData(false, false)]
        public void CompareAppliesConditionalTableStylesToCellText(bool firstRowLook, bool expectHeaderChange) {
            string source = CreateEffectiveFormattingDocument($"table_style_source_{firstRowLook}", main => AddConditionalTableStyle(main, bold: true, firstRowLook));
            string target = CreateEffectiveFormattingDocument($"table_style_target_{firstRowLook}", main => AddConditionalTableStyle(main, bold: false, firstRowLook));

            WordComparisonResult result = WordDocumentComparer.Compare(source, target);

            // Only the header row's text uses the first-row region, and only while the table's look turns it on.
            Assert.Equal(expectHeaderChange, result.Findings.Any(finding => IsCellFormattingFinding(finding) && finding.TargetText == "Header"));
            Assert.DoesNotContain(result.Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Body");
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void CompareAppliesConditionalTableStyleCellShading(bool inContentControl) {
            string source = CreateEffectiveFormattingDocument($"table_shading_source_{inContentControl}", main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerFill: "D9E2F3");
                if (inContentControl) WrapCellParagraphsInContentControls(main);
            });
            string target = CreateEffectiveFormattingDocument($"table_shading_target_{inContentControl}", main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerFill: "FBE4D5");
                if (inContentControl) WrapCellParagraphsInContentControls(main);
            });

            WordComparisonResult result = WordDocumentComparer.Compare(source, target);

            Assert.Contains(result.Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Header");
            Assert.DoesNotContain(result.Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Body");
        }

        [Fact]
        public void CompareResolvesCellBordersEdgeByEdge() {
            // The header cell sets its own top border; its left border still comes from the style.
            string source = CreateEffectiveFormattingDocument("table_border_source", main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerCellProperties: new TableCellBorders(new LeftBorder { Val = BorderValues.Single, Size = 8, Color = "1F4E79" }));
                SetHeaderCellProperties(main, new TableCellBorders(new TopBorder { Val = BorderValues.Single, Size = 8, Color = "000000" }));
            });
            string target = CreateEffectiveFormattingDocument("table_border_target", main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerCellProperties: new TableCellBorders(new LeftBorder { Val = BorderValues.Single, Size = 8, Color = "C00000" }));
                SetHeaderCellProperties(main, new TableCellBorders(new TopBorder { Val = BorderValues.Single, Size = 8, Color = "000000" }));
            });

            Assert.Contains(WordDocumentComparer.Compare(source, target).Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Header");
        }

        [Fact]
        public void CompareTreatsCellPropertiesReachedInADifferentOrderAsUnchanged() {
            Shading Shade() => new() { Val = ShadingPatternValues.Clear, Fill = "D9E2F3" };
            TableCellVerticalAlignment Center() => new() { Val = TableVerticalAlignmentValues.Center };
            // The source style sets both properties; the target style sets the alignment and the cell adds the same
            // shading, so the properties merge in a different order but with the same result. Both header cells have
            // their own properties, so the cells compare by formatting, not by structure.
            string source = CreateEffectiveFormattingDocument("table_order_source", main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerCellProperties: new TableCellProperties(Shade(), Center()));
                SetHeaderCellProperties(main, Center());
            });
            string target = CreateEffectiveFormattingDocument("table_order_target", main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerCellProperties: new TableCellProperties(Center()));
                SetHeaderCellProperties(main, Shade());
            });

            Assert.DoesNotContain(WordDocumentComparer.Compare(source, target).Findings, finding => finding.Scope == WordComparisonScope.TableCell);
        }

        [Fact]
        public void CompareTreatsStartAndLeftCellMarginsAsTheSameEdge() {
            // The style's left margin differs, but each cell overrides it with its own start margin.
            string Create(string name, string styleLeft) => CreateEffectiveFormattingDocument(name, main => {
                AddConditionalTableStyle(main, bold: false, firstRowLook: true, headerCellProperties: new TableCellMargin(new LeftMargin { Width = styleLeft, Type = TableWidthUnitValues.Dxa }));
                SetHeaderCellProperties(main, new TableCellMargin(new StartMargin { Width = "100", Type = TableWidthUnitValues.Dxa }));
            });

            Assert.DoesNotContain(WordDocumentComparer.Compare(Create("table_margin_source", "200"), Create("table_margin_target", "400")).Findings, IsCellFormattingFinding);
        }

        [Fact]
        public void CompareIgnoresCaseAndWhitespaceInCellFormattingWhenAsked() {
            string source = CreateEffectiveFormattingDocument("table_case_source", main => AddTableWithStyle(main, "TableGrid", rows: 2, firstRowLook: false));
            string target = CreateEffectiveFormattingDocument("table_case_target", main => {
                AddTableWithStyle(main, "TableGrid", rows: 2, firstRowLook: false);
                main.Document!.Body!.Descendants<Text>().First(text => text.Text == "Header").Text = "header ";
            });

            WordComparisonResult result = WordDocumentComparer.Compare(source, target, options: new WordComparisonOptions { IgnoreCase = true, IgnoreWhitespace = true });

            Assert.DoesNotContain(result.Findings, IsCellFormattingFinding);
        }

        [Fact]
        public void CompareAppliesTableStyleBandingToCellText() {
            string source = CreateEffectiveFormattingDocument("table_band_source", main => AddBandedTableStyle(main, rowBandSize: 1));
            string target = CreateEffectiveFormattingDocument("table_band_target", main => AddBandedTableStyle(main, rowBandSize: 2));

            WordComparisonResult result = WordDocumentComparer.Compare(source, target);

            // One row per band puts rows 1, 2 and 3 in bands one, two and one; two rows per band puts them in one, one and two.
            Assert.Contains(result.Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Row 2");
            Assert.Contains(result.Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Row 3");
            Assert.DoesNotContain(result.Findings, finding => IsCellFormattingFinding(finding) && finding.TargetText == "Row 1");
        }

        [Fact]
        public void CompareAppliesNumberingLevelFormattingToParagraphs() {
            string source = CreateEffectiveFormattingDocument("numbering_source", main => { }, list: true);
            string indented = CreateEffectiveFormattingDocument("numbering_indented", main => EditFirstLevel(main, level =>
                level.PreviousParagraphProperties = new PreviousParagraphProperties(new Indentation { Left = "1440", Hanging = "360" })), list: true);
            string redMarker = CreateEffectiveFormattingDocument("numbering_marker", main => EditFirstLevel(main, level =>
                level.NumberingSymbolRunProperties = new NumberingSymbolRunProperties(new Color { Val = "C00000" })), list: true);

            Assert.True(HasParagraphFormattingFinding(source, indented));
            // The level's run properties format the bullet, so the paragraph changes and its text doesn't.
            Assert.True(HasParagraphFormattingFinding(source, redMarker));
            Assert.DoesNotContain(WordDocumentComparer.Compare(source, redMarker).Findings, IsRunFormattingFinding);
        }

        [Fact]
        public void CompareAppliesNumberingLevelsThroughParagraphStyles() {
            // The paragraph is numbered through its style; the level is the one linked to that style.
            string source = CreateEffectiveFormattingDocument("numbering_style_source", main => LinkStyleToFirstLevel(main), list: true);
            string target = CreateEffectiveFormattingDocument("numbering_style_target", main => {
                LinkStyleToFirstLevel(main);
                EditFirstLevel(main, level => level.PreviousParagraphProperties = new PreviousParagraphProperties(new Indentation { Left = "2160" }));
            }, list: true);

            Assert.True(HasParagraphFormattingFinding(source, target));
        }

        [Fact]
        public void CompareLeavesOutNumberingLevelsLinkedOnlyFromTheLevel() {
            // The style names no numbering, and Word doesn't number a paragraph for the level's w:pStyle alone.
            string source = CreateEffectiveFormattingDocument("numbering_level_link_source", main => LinkStyleToFirstLevel(main, styleNumbering: false), list: true);
            string target = CreateEffectiveFormattingDocument("numbering_level_link_target", main => {
                LinkStyleToFirstLevel(main, styleNumbering: false);
                EditFirstLevel(main, level => level.PreviousParagraphProperties = new PreviousParagraphProperties(new Indentation { Left = "2160" }));
            }, list: true);

            Assert.False(HasParagraphFormattingFinding(source, target));
        }

        [Fact]
        public void CompareAppliesAConditionalTableStyleThatSetsOnlyCellMargins() {
            string Create(string name, string margin) => CreateEffectiveFormattingDocument(name, main =>
                AddConditionalTableStyle(main, bold: null, firstRowLook: true, headerCellProperties: new TableCellMargin(new TopMargin { Width = margin, Type = TableWidthUnitValues.Dxa })));

            Assert.Contains(WordDocumentComparer.Compare(Create("table_margin_only_source", "100"), Create("table_margin_only_target", "200")).Findings,
                finding => IsCellFormattingFinding(finding) && finding.TargetText == "Header");
        }

        [Fact]
        public void CompareKeepsTheStyleRightIndentUnderANumberingLevel() {
            // The bullet level sets the left and hanging indents; the right indent still comes from the paragraph style.
            string Create(string name, string right, string? firstLine = null) => CreateEffectiveFormattingDocument(name, main => {
                Styles styles = main.StyleDefinitionsPart!.Styles!;
                styles.Append(new Style(new StyleName { Val = "Compare Indented" }, new StyleParagraphProperties(new Indentation { Right = right, FirstLine = firstLine })) {
                    Type = StyleValues.Paragraph, StyleId = "CompareIndented", CustomStyle = true
                });
                styles.Save();
                ParagraphProperties properties = main.Document!.Body!.Elements<Paragraph>().First().ParagraphProperties!;
                properties.ParagraphStyleId = new ParagraphStyleId { Val = "CompareIndented" };
            }, list: true);

            Assert.True(HasParagraphFormattingFinding(Create("numbering_right_source", "0"), Create("numbering_right_target", "720")));
            // The level's hanging indent replaces the style's first-line indent, so a different one there doesn't show.
            Assert.False(HasParagraphFormattingFinding(Create("numbering_first_line_source", "0", "0"), Create("numbering_first_line_target", "0", "360")));
        }

        [Fact]
        public void CompareFollowsANumberingStyleLinkThroughTheBaseStyle() {
            // The list's definition links to a numbering style that inherits its numbering from the style it's based on.
            string Create(string name, string? left) => CreateEffectiveFormattingDocument(name, main => {
                Numbering numbering = main.NumberingDefinitionsPart!.Numbering!;
                int numberId = numbering.Elements<NumberingInstance>().First().NumberID!.Value;
                Styles styles = main.StyleDefinitionsPart!.Styles!;
                styles.Append(new Style(new StyleName { Val = "Compare List Base" }, new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = numberId }))) {
                    Type = StyleValues.Numbering, StyleId = "CompareListBase", CustomStyle = true
                });
                styles.Append(new Style(new StyleName { Val = "Compare List" }, new BasedOn { Val = "CompareListBase" }) {
                    Type = StyleValues.Numbering, StyleId = "CompareList", CustomStyle = true
                });
                styles.Save();
                int abstractId = numbering.Elements<AbstractNum>().Max(item => item.AbstractNumberId!.Value) + 1;
                int linkedNumberId = numbering.Elements<NumberingInstance>().Max(item => item.NumberID!.Value) + 1;
                numbering.InsertBefore(new AbstractNum(new NumberingStyleLink { Val = "CompareList" }) { AbstractNumberId = abstractId }, numbering.Elements<NumberingInstance>().First());
                numbering.Append(new NumberingInstance(new AbstractNumId { Val = abstractId }) { NumberID = linkedNumberId });
                numbering.Save();
                if (left != null) EditFirstLevel(main, level => level.PreviousParagraphProperties = new PreviousParagraphProperties(new Indentation { Left = left }));
                main.Document!.Body!.Elements<Paragraph>().First().ParagraphProperties!.NumberingProperties =
                    new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = linkedNumberId });
            }, list: true);

            Assert.True(HasParagraphFormattingFinding(Create("numbering_based_link_source", null), Create("numbering_based_link_target", "2160")));
        }

        [Fact]
        public void CompareIncludesANoteReferenceInCellFormatting() {
            string Create(string name, string color) {
                string path = Path.Combine(_directoryWithFiles, $"compare_effective_{name}.docx");
                using (WordDocument document = WordDocument.Create(path)) {
                    WordParagraph paragraph = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
                    paragraph.Text("Cell");
                    paragraph.AddFootnote("Note.");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                Run reference = package.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>().First().Ancestors<Run>().First();
                reference.RunProperties ??= new RunProperties();
                reference.RunProperties.Append(new Color { Val = color });
                package.MainDocumentPart.Document.Save();
                return path;
            }

            Assert.Contains(WordDocumentComparer.Compare(Create("cell_note_source", "000000"), Create("cell_note_target", "C00000")).Findings, IsCellFormattingFinding);
        }

        [Fact]
        public void CompareTreatsANoteReferenceInItsOwnRunOrInTheTextRunAlike() {
            string Create(string name, bool ownRun) {
                string path = Path.Combine(_directoryWithFiles, $"compare_effective_{name}.docx");
                using (WordDocument document = WordDocument.Create(path)) {
                    WordParagraph paragraph = document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
                    paragraph.Text("Cell");
                    paragraph.AddFootnote("Note.");
                    document.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                FootnoteReference reference = package.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>().First();
                Run referenceRun = reference.Ancestors<Run>().First();
                referenceRun.RunProperties?.Remove();
                if (!ownRun) {
                    // The same reference, unformatted, moved into the run that holds the text.
                    Run textRun = referenceRun.Parent!.Elements<Run>().First(run => run.InnerText == "Cell");
                    textRun.RunProperties?.Remove();
                    reference.Remove();
                    textRun.Append(reference);
                    referenceRun.Remove();
                }
                package.MainDocumentPart.Document.Save();
                return path;
            }

            Assert.DoesNotContain(WordDocumentComparer.Compare(Create("cell_note_split", true), Create("cell_note_joined", false)).Findings, IsCellFormattingFinding);
        }

        private string CreateEffectiveFormattingDocument(string name, Action<MainDocumentPart> edit, bool list = false) {
            string path = Path.Combine(_directoryWithFiles, $"compare_effective_{name}.docx");
            using (WordDocument document = WordDocument.Create(path)) {
                if (list) document.AddList(WordListStyle.Bulleted).AddItem("Item");
                else document.AddParagraph("Formatted text");
                document.Save();
            }

            using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
            edit(package.MainDocumentPart!);
            package.MainDocumentPart!.Document!.Save();
            return path;
        }

        private static bool IsRunFormattingFinding(WordComparisonFinding finding) =>
            finding.Scope == WordComparisonScope.Run && finding.Message == "Run formatting changed.";

        private static bool IsCellFormattingFinding(WordComparisonFinding finding) =>
            finding.Scope == WordComparisonScope.TableCell && finding.Message == "Table cell formatting changed.";

        private static bool HasRunFormattingFinding(string source, string target) =>
            WordDocumentComparer.Compare(source, target).Findings.Any(IsRunFormattingFinding);

        private static bool HasParagraphFormattingFinding(string source, string target) =>
            WordDocumentComparer.Compare(source, target).Findings.Any(finding =>
                finding.Scope == WordComparisonScope.Paragraph && finding.Message == "Paragraph effective formatting changed.");

        private static void SetFirstRunColor(MainDocumentPart main, Color color) {
            Run run = main.Document!.Body!.Descendants<Run>().First();
            run.RunProperties ??= new RunProperties();
            run.RunProperties.Color = color;
        }

        private static void SetFirstRunFonts(MainDocumentPart main, RunFonts fonts) {
            Run run = main.Document!.Body!.Descendants<Run>().First();
            run.RunProperties ??= new RunProperties();
            run.RunProperties.RunFonts = fonts;
        }

        private static void SetEastAsianThemeLanguage(MainDocumentPart main, string language) {
            SetFirstRunFonts(main, new RunFonts { EastAsiaTheme = ThemeFontValues.MinorEastAsia });
            A.MinorFont fonts = main.ThemePart!.Theme!.ThemeElements!.FontScheme!.MinorFont!;
            fonts.EastAsianFont!.Typeface = string.Empty;
            fonts.RemoveAllChildren<A.SupplementalFont>();
            fonts.Append(new A.SupplementalFont { Script = "Jpan", Typeface = "Yu Mincho" }, new A.SupplementalFont { Script = "Hans", Typeface = "SimSun" });
            main.ThemePart.Theme.Save();
            Settings settings = main.DocumentSettingsPart!.Settings!;
            settings.RemoveAllChildren<ThemeFontLanguages>();
            settings.Append(new ThemeFontLanguages { Val = "en-US", EastAsia = language });
            settings.Save();
        }

        private static void AddTableWithStyle(MainDocumentPart main, string styleId, int rows, bool firstRowLook) {
            Body body = main.Document!.Body!;
            var table = new Table(new TableProperties(
                new TableStyle { Val = styleId },
                new TableLook { FirstRow = firstRowLook, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = false, NoVerticalBand = true }),
                new TableGrid(new GridColumn { Width = "4000" }));
            for (int index = 1; index <= rows; index++) {
                string text = rows == 2 ? (index == 1 ? "Header" : "Body") : "Row " + index;
                table.Append(new TableRow(new TableCell(new Paragraph(new Run(new Text(text))))));
            }
            body.InsertAt(table, 0);
        }

        private static void AddConditionalTableStyle(MainDocumentPart main, bool? bold, bool firstRowLook, string? headerFill = null, OpenXmlElement? headerCellProperties = null) {
            var firstRow = new TableStyleProperties { Type = TableStyleOverrideValues.FirstRow };
            if (bold.HasValue) firstRow.Append(new RunPropertiesBaseStyle(new Bold { Val = bold.Value }));
            if (headerFill != null) {
                firstRow.Append(new TableStyleConditionalFormattingTableCellProperties(new Shading { Val = ShadingPatternValues.Clear, Fill = headerFill }));
            } else if (headerCellProperties is TableCellProperties cellProperties) {
                firstRow.Append(new TableStyleConditionalFormattingTableCellProperties(cellProperties.ChildElements.Select(child => child.CloneNode(true))));
            } else if (headerCellProperties != null) {
                firstRow.Append(new TableStyleConditionalFormattingTableCellProperties(headerCellProperties));
            }
            Styles styles = main.StyleDefinitionsPart!.Styles!;
            styles.Append(new Style(new StyleName { Val = "Compare Header Table" }, firstRow) {
                Type = StyleValues.Table, StyleId = "CompareHeaderTable", CustomStyle = true
            });
            styles.Save();
            AddTableWithStyle(main, "CompareHeaderTable", rows: 2, firstRowLook);
        }

        private static void SetHeaderCellProperties(MainDocumentPart main, OpenXmlElement property) {
            TableCell header = main.Document!.Body!.Descendants<TableCell>().First();
            header.TableCellProperties ??= new TableCellProperties();
            header.TableCellProperties.Append(property);
        }

        private static void WrapCellParagraphsInContentControls(MainDocumentPart main) {
            foreach (TableCell cell in main.Document!.Body!.Descendants<TableCell>().ToList()) {
                Paragraph paragraph = cell.Elements<Paragraph>().First();
                paragraph.Remove();
                cell.Append(new SdtBlock(new SdtProperties(new Tag { Val = "Cell" }), new SdtContentBlock(paragraph)));
            }
        }

        private static void AddBandedTableStyle(MainDocumentPart main, int rowBandSize) {
            var band2 = new TableStyleProperties { Type = TableStyleOverrideValues.Band2Horizontal };
            band2.Append(new RunPropertiesBaseStyle(new Italic()));
            Styles styles = main.StyleDefinitionsPart!.Styles!;
            styles.Append(new Style(
                new StyleName { Val = "Compare Banded Table" },
                new StyleTableProperties(new TableStyleRowBandSize { Val = rowBandSize }),
                band2) {
                Type = StyleValues.Table, StyleId = "CompareBandedTable", CustomStyle = true
            });
            styles.Save();
            AddTableWithStyle(main, "CompareBandedTable", rows: 3, firstRowLook: false);
        }

        private static void EditFirstLevel(MainDocumentPart main, Action<Level> edit) {
            Numbering numbering = main.NumberingDefinitionsPart!.Numbering!;
            int abstractId = numbering.Elements<NumberingInstance>().First().AbstractNumId!.Val!.Value;
            AbstractNum definition = numbering.Elements<AbstractNum>().First(item => item.AbstractNumberId?.Value == abstractId);
            edit(definition.Elements<Level>().First(level => level.LevelIndex?.Value == 0));
            numbering.Save();
        }

        private static void LinkStyleToFirstLevel(MainDocumentPart main, bool styleNumbering = true) {
            Numbering numbering = main.NumberingDefinitionsPart!.Numbering!;
            int numberId = numbering.Elements<NumberingInstance>().First().NumberID!.Value;
            Styles styles = main.StyleDefinitionsPart!.Styles!;
            styles.Append(new Style(
                new StyleName { Val = "Compare Numbered" },
                new StyleParagraphProperties(styleNumbering ? new NumberingProperties(new NumberingId { Val = numberId }) : new KeepNext())) {
                Type = StyleValues.Paragraph, StyleId = "CompareNumbered", CustomStyle = true
            });
            styles.Save();
            EditFirstLevel(main, level => level.ParagraphStyleIdInLevel = new ParagraphStyleIdInLevel { Val = "CompareNumbered" });

            Paragraph paragraph = main.Document!.Body!.Elements<Paragraph>().First();
            paragraph.ParagraphProperties = new ParagraphProperties(new ParagraphStyleId { Val = "CompareNumbered" });
        }
    }
}
