using DocumentFormat.OpenXml.Office2013.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CompareStructureOptionsIgnoreWhitespaceAndCaseTextDifferences() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_text_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Policy   Owner");
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_text_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("policy owner");
                document.Save();
            }

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding => finding.Scope == WordComparisonScope.Paragraph);

            WordComparisonResult ignoredResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                IgnoreWhitespace = true,
                IgnoreCase = true
            });

            Assert.False(ignoredResult.HasChanges);
        }

        [Fact]
        public void CompareStructureOptionsCanDisableFieldAndContentControlFindings() {
            string fieldSourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_field_source.docx");
            CreateDocumentWithSimpleField(fieldSourcePath, " AUTHOR ", "Alice");
            string fieldTargetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_field_target.docx");
            CreateDocumentWithSimpleField(fieldTargetPath, " TITLE ", "Quarterly report");

            WordComparisonResult fieldResult = WordDocumentComparer.Compare(
                fieldSourcePath,
                fieldTargetPath,
                options: new WordComparisonOptions {
                CompareFields = false
            });
            Assert.DoesNotContain(fieldResult.Findings, finding => finding.Scope == WordComparisonScope.Field);

            string controlSourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_control_source.docx");
            CreateDocumentWithBoundContentControl(
                controlSourcePath,
                alias: "Client",
                tag: "Client.Name",
                storeItemId: "{11111111-1111-1111-1111-111111111111}",
                xpath: "/root/client/name",
                text: "Contoso");
            string controlTargetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_control_target.docx");
            CreateDocumentWithBoundContentControl(
                controlTargetPath,
                alias: "Customer",
                tag: "Customer.Name",
                storeItemId: "{22222222-2222-2222-2222-222222222222}",
                xpath: "/root/customer/name",
                text: "Contoso");

            WordComparisonResult controlResult = WordDocumentComparer.Compare(
                controlSourcePath,
                controlTargetPath,
                options: new WordComparisonOptions {
                CompareContentControls = false
            });
            Assert.DoesNotContain(controlResult.Findings, finding => finding.Scope == WordComparisonScope.ContentControl);
        }

        [Fact]
        public void CompareStructureOptionsCanDisableRunFormattingFindings() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_format_source.docx");
            CreateDocumentWithSingleRun(sourcePath, bold: false);
            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_format_target.docx");
            CreateDocumentWithSingleRun(targetPath, bold: true);

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Run &&
                finding.Message == "Run formatting changed.");

            WordComparisonResult ignoredResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareRunFormatting = false
            });
            Assert.DoesNotContain(ignoredResult.Findings, finding => finding.Scope == WordComparisonScope.Run);
        }

        [Fact]
        public void CompareStructureOptionsCanDisableParagraphStyleIdFindings() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_paragraph_style_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Same styled text").Style = WordParagraphStyles.Normal;
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_paragraph_style_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Same styled text").Style = WordParagraphStyles.Heading1;
                document.Save();
            }

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.Message == "Paragraph style id changed.");

            WordComparisonResult ignoredResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareParagraphStyleIds = false
            });
            Assert.DoesNotContain(ignoredResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.Message == "Paragraph style id changed.");
        }

        [Fact]
        public void CompareStructureOptionsCanDisableRunStyleIdFindings() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_run_style_source.docx");
            CreateDocumentWithRunStyle(sourcePath, runStyleId: "Emphasis");

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_run_style_target.docx");
            CreateDocumentWithRunStyle(targetPath, runStyleId: "Strong");

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Run &&
                finding.Message == "Run formatting changed.");

            WordComparisonResult ignoredResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareRunStyleIds = false
            });
            Assert.DoesNotContain(ignoredResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Run &&
                finding.Message == "Run formatting changed.");
        }

        [Fact]
        public void CompareStructureReportsEffectiveFormattingChangesFromStyleDefinitions() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_effective_format_source.docx");
            CreateDocumentWithInheritedComparisonStyle(sourcePath, paragraphSpacingAfter: "120", runColor: "1F4E79");

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_effective_format_target.docx");
            CreateDocumentWithInheritedComparisonStyle(targetPath, paragraphSpacingAfter: "240", runColor: "C00000");

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(defaultResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Paragraph &&
                finding.Message == "Paragraph effective formatting changed.");
            Assert.Contains(defaultResult.Findings, finding =>
                finding.Scope == WordComparisonScope.Run &&
                finding.Message == "Run formatting changed." &&
                finding.SourceText == "Inherited formatting text" &&
                finding.TargetText == "Inherited formatting text");

            WordComparisonResult directOnlyResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareEffectiveFormatting = false
            });
            Assert.False(directOnlyResult.HasChanges);
        }

        [Fact]
        public void CompareStructureReportsStableEffectiveFormattingAndMoveLimitations() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_limitations_source.docx");
            CreateImportedMoveAndFormattingRevisionDocument(sourcePath, "Limit source", "Reviewer");
            SetFirstRunThemeColor(sourcePath, ThemeColorValues.Accent1);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_limitations_target.docx");
            CreateImportedMoveAndFormattingRevisionDocument(targetPath, "Limit target", "Reviewer");
            SetFirstRunThemeColor(targetPath, ThemeColorValues.Accent2);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.True(result.HasLimitations);
            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-theme-resolution" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "move-semantics-revision-metadata-only" &&
                limitation.Message.Contains("insert/delete", StringComparison.Ordinal));

            using System.Text.Json.JsonDocument report = System.Text.Json.JsonDocument.Parse(result.ToJson());
            Assert.True(report.RootElement.GetProperty("hasLimitations").GetBoolean());
            Assert.Equal(result.Limitations.Count, report.RootElement.GetProperty("limitationCount").GetInt32());
            Assert.Contains("## Limitations", result.ToMarkdown(), StringComparison.Ordinal);
        }

        [Fact]
        public void CompareStructureOmitsMoveLimitationWhenRevisionComparisonIsDisabled() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_move_disabled_source.docx");
            CreateImportedMoveAndFormattingRevisionDocument(sourcePath, "Move source", "Reviewer");
            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_move_disabled_target.docx");
            CreateImportedMoveAndFormattingRevisionDocument(targetPath, "Move target", "Reviewer");

            WordComparisonResult result = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareRevisions = false,
                CompareEffectiveFormatting = false
            });

            Assert.DoesNotContain(result.Limitations, limitation => limitation.Code == "move-semantics-revision-metadata-only");
        }

        [Fact]
        public void CompareStructureReportsThemeLimitationFromUsedStyleDefinitions() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_style_theme_source.docx");
            CreateDocumentWithInheritedComparisonStyle(sourcePath, paragraphSpacingAfter: "120", runColor: "1F4E79");
            SetComparisonStyleThemeColor(sourcePath, ThemeColorValues.Accent1);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_style_theme_target.docx");
            CreateDocumentWithInheritedComparisonStyle(targetPath, paragraphSpacingAfter: "120", runColor: "1F4E79");
            SetComparisonStyleThemeColor(targetPath, ThemeColorValues.Accent2);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-theme-resolution" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsThemeLimitationFromDifferingDocumentDefaults() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_doc_defaults_theme_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Unstyled themed text");
                document.Save();
            }
            SetDocDefaultsThemeFont(sourcePath, ThemeFontValues.MinorHighAnsi);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_doc_defaults_theme_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Unstyled themed text");
                document.Save();
            }
            SetDocDefaultsThemeFont(targetPath, ThemeFontValues.MajorHighAnsi);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-theme-resolution" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsDocumentDefaultThemeUnderExplicitCharacterStyles() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_styled_doc_defaults_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Explicitly styled themed text");
                document.Save();
            }
            SetFirstRunCharacterStyle(sourcePath, "DefaultParagraphFont");
            SetDocDefaultsThemeFont(sourcePath, ThemeFontValues.MinorHighAnsi);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_styled_doc_defaults_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Explicitly styled themed text");
                document.Save();
            }
            SetFirstRunCharacterStyle(targetPath, "DefaultParagraphFont");
            SetDocDefaultsThemeFont(targetPath, ThemeFontValues.MajorHighAnsi);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-theme-resolution" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsThemeLimitationFromDefaultParagraphStyle() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_default_style_theme_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Unstyled default-themed text");
                document.Save();
            }
            SetDefaultParagraphStyleThemeColor(sourcePath, ThemeColorValues.Accent1);

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_default_style_theme_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Unstyled default-themed text");
                document.Save();
            }
            SetDefaultParagraphStyleThemeColor(targetPath, ThemeColorValues.Accent2);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-theme-resolution" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsNumberingLimitationFromUsedParagraphStyle() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_style_numbering_source.docx");
            CreateDocumentWithStyleInheritedNumbering(sourcePath);
            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_style_numbering_target.docx");
            CreateDocumentWithStyleInheritedNumbering(targetPath);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-numbering-level-styles" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsNumberingInheritedFromDefaultParagraphStyleWithEffects() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_default_effects_numbering_source.docx");
            CreateDocumentWithDefaultEffectsNumbering(sourcePath);
            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_default_effects_numbering_target.docx");
            CreateDocumentWithDefaultEffectsNumbering(targetPath);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-numbering-level-styles" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsConditionalTableLimitOnlyForUsedConditionalStyleChain() {
            string plainSourcePath = Path.Combine(_directoryWithFiles, "compare_structure_plain_table_style_source.docx");
            CreateDocumentWithComparisonTableStyle(plainSourcePath, includeConditionalBaseStyle: false);
            string plainTargetPath = Path.Combine(_directoryWithFiles, "compare_structure_plain_table_style_target.docx");
            CreateDocumentWithComparisonTableStyle(plainTargetPath, includeConditionalBaseStyle: false);

            WordComparisonResult plain = WordDocumentComparer.Compare(plainSourcePath, plainTargetPath);

            Assert.DoesNotContain(plain.Limitations, limitation => limitation.Code == "effective-formatting-conditional-table-styles");

            string conditionalSourcePath = Path.Combine(_directoryWithFiles, "compare_structure_conditional_table_style_source.docx");
            CreateDocumentWithComparisonTableStyle(conditionalSourcePath, includeConditionalBaseStyle: true);
            string conditionalTargetPath = Path.Combine(_directoryWithFiles, "compare_structure_conditional_table_style_target.docx");
            CreateDocumentWithComparisonTableStyle(conditionalTargetPath, includeConditionalBaseStyle: true);

            WordComparisonResult conditional = WordDocumentComparer.Compare(conditionalSourcePath, conditionalTargetPath);

            Assert.Contains(conditional.Limitations, limitation =>
                limitation.Code == "effective-formatting-conditional-table-styles" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureReportsConditionalTableLimitFromDefaultTableStyle() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_default_conditional_table_source.docx");
            CreateDocumentWithDefaultConditionalTableStyle(sourcePath);
            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_default_conditional_table_target.docx");
            CreateDocumentWithDefaultConditionalTableStyle(targetPath);

            WordComparisonResult result = WordDocumentComparer.Compare(sourcePath, targetPath);

            Assert.Contains(result.Limitations, limitation =>
                limitation.Code == "effective-formatting-conditional-table-styles" &&
                limitation.SourceContainsShape &&
                limitation.TargetContainsShape);
        }

        [Fact]
        public void CompareStructureOptionsCanDisableImageFindings() {
            string logoPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string replacementPath = Path.Combine(_directoryWithImages, "Kulek.jpg");

            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_image_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph().AddImage(logoPath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_image_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph().AddImage(replacementPath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding => finding.Scope == WordComparisonScope.Image);

            WordComparisonResult ignoredResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareImages = false
            });
            Assert.DoesNotContain(ignoredResult.Findings, finding => finding.Scope == WordComparisonScope.Image);
        }

        [Fact]
        public void CompareStructureOptionsCanFilterOutputByIncludedAndExcludedScopes() {
            string logoPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
            string replacementPath = Path.Combine(_directoryWithImages, "Kulek.jpg");

            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_scope_filter_source.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Source paragraph");
                document.AddParagraph().AddImage(logoPath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_scope_filter_target.docx");
            using (WordDocument document = WordDocument.Create(targetPath)) {
                document.AddParagraph("Target paragraph");
                document.AddParagraph().AddImage(replacementPath, OfficeIMO.OfficeLength.Pixels(80), OfficeIMO.OfficeLength.Pixels(40));
                document.Save();
            }

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding => finding.Scope == WordComparisonScope.Paragraph);
            Assert.Contains(defaultResult.Findings, finding => finding.Scope == WordComparisonScope.Image);

            WordComparisonResult imageOnly = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                IncludedScopes = new HashSet<WordComparisonScope> {
                    WordComparisonScope.Image
                }
            });
            Assert.NotEmpty(imageOnly.Findings);
            Assert.All(imageOnly.Findings, finding => Assert.Equal(WordComparisonScope.Image, finding.Scope));

            WordComparisonResult withoutImages = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                ExcludedScopes = new HashSet<WordComparisonScope> {
                    WordComparisonScope.Image
                }
            });
            Assert.Contains(withoutImages.Findings, finding => finding.Scope == WordComparisonScope.Paragraph);
            Assert.DoesNotContain(withoutImages.Findings, finding => finding.Scope == WordComparisonScope.Image);
        }

        [Fact]
        public void CompareStructureOptionsCanIgnoreGeneratedIdsAndVolatileMetadata() {
            string sourcePath = Path.Combine(_directoryWithFiles, "compare_structure_options_generated_source.docx");
            CreateDocumentWithStableReviewContent(
                sourcePath,
                commentDate: new DateTime(2026, 1, 1, 10, 0, 0, DateTimeKind.Utc),
                commentParaId: "AAAA1111",
                revisionDate: new DateTime(2026, 1, 1, 11, 0, 0, DateTimeKind.Utc),
                revisionId: "101");

            string targetPath = Path.Combine(_directoryWithFiles, "compare_structure_options_generated_target.docx");
            CreateDocumentWithStableReviewContent(
                targetPath,
                commentDate: new DateTime(2026, 2, 1, 10, 0, 0, DateTimeKind.Utc),
                commentParaId: "BBBB2222",
                revisionDate: new DateTime(2026, 2, 1, 11, 0, 0, DateTimeKind.Utc),
                revisionId: "202");

            WordComparisonResult defaultResult = WordDocumentComparer.Compare(sourcePath, targetPath);
            Assert.Contains(defaultResult.Findings, finding => finding.Scope == WordComparisonScope.Comment);
            Assert.Contains(defaultResult.Findings, finding => finding.Scope == WordComparisonScope.Revision);

            WordComparisonResult ignoredResult = WordDocumentComparer.Compare(
                sourcePath,
                targetPath,
                options: new WordComparisonOptions {
                CompareGeneratedIds = false,
                CompareVolatileMetadata = false
            });

            Assert.DoesNotContain(ignoredResult.Findings, finding => finding.Scope == WordComparisonScope.Comment);
            Assert.DoesNotContain(ignoredResult.Findings, finding => finding.Scope == WordComparisonScope.Revision);
        }

        private static void CreateDocumentWithSingleRun(string path, bool bold) {
            using WordDocument document = WordDocument.Create(path);
            document.AddParagraph("Same text");
            document.Save();

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Run run = wordDocument.MainDocumentPart!.Document.Body!.Descendants<Run>().First();
            run.RunProperties ??= new RunProperties();
            run.RunProperties.Bold = bold ? new Bold() : null;
            wordDocument.MainDocumentPart.Document.Save();
        }

        private static void CreateDocumentWithRunStyle(string path, string runStyleId) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Same run style text");
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Run run = wordDocument.MainDocumentPart!.Document.Body!.Descendants<Run>().First();
            run.RunProperties ??= new RunProperties();
            run.RunProperties.RunStyle = new RunStyle {
                Val = runStyleId
            };
            wordDocument.MainDocumentPart.Document.Save();
        }

        private static void CreateDocumentWithInheritedComparisonStyle(string path, string paragraphSpacingAfter, string runColor) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Inherited formatting text");
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
            StyleDefinitionsPart stylePart = mainPart.StyleDefinitionsPart ?? mainPart.AddNewPart<StyleDefinitionsPart>();
            Styles styles = stylePart.Styles ??= new Styles();

            foreach (Style existing in styles.Elements<Style>()
                .Where(style =>
                    string.Equals(style.StyleId?.Value, "OfficeIMOEffectiveBase", StringComparison.Ordinal) ||
                    string.Equals(style.StyleId?.Value, "OfficeIMOEffectiveDerived", StringComparison.Ordinal))
                .ToList()) {
                existing.Remove();
            }

            styles.Append(
                new Style(
                    new StyleName { Val = "OfficeIMO Effective Base" },
                    new BasedOn { Val = "Normal" },
                    new StyleParagraphProperties(
                        new SpacingBetweenLines { After = paragraphSpacingAfter }),
                    new StyleRunProperties(
                        new DocumentFormat.OpenXml.Wordprocessing.Color { Val = runColor })) {
                    Type = StyleValues.Paragraph,
                    StyleId = "OfficeIMOEffectiveBase",
                    CustomStyle = true
                });
            styles.Append(
                new Style(
                    new StyleName { Val = "OfficeIMO Effective Derived" },
                    new BasedOn { Val = "OfficeIMOEffectiveBase" }) {
                    Type = StyleValues.Paragraph,
                    StyleId = "OfficeIMOEffectiveDerived",
                    CustomStyle = true
                });
            stylePart.Styles.Save();

            Paragraph paragraph = mainPart.Document.Body!.Elements<Paragraph>().First();
            paragraph.ParagraphProperties = new ParagraphProperties(
                new ParagraphStyleId { Val = "OfficeIMOEffectiveDerived" });
            mainPart.Document.Save();
        }

        private static void CreateDocumentWithStableReviewContent(
            string path,
            DateTime commentDate,
            string commentParaId,
            DateTime revisionDate,
            string revisionId) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Review target").AddComment("Alice Reviewer", "AR", "Same review note.");
                document.AddParagraph("Tracked ").AddInsertedText("Same revision", "Alice Reviewer", revisionDate);
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
            Comment comment = mainPart.WordprocessingCommentsPart!.Comments!.Elements<Comment>().Single();
            comment.Date = commentDate;
            mainPart.WordprocessingCommentsPart.Comments.Save();

            CommentEx commentEx = mainPart.WordprocessingCommentsExPart!.CommentsEx!.Elements<CommentEx>().Single();
            commentEx.ParaId = commentParaId;
            mainPart.WordprocessingCommentsExPart.CommentsEx.Save();

            InsertedRun inserted = mainPart.Document.Body!.Descendants<InsertedRun>().Single();
            inserted.Id = revisionId;
            inserted.Date = revisionDate;
            mainPart.Document.Save();
        }

        private static void SetFirstRunThemeColor(string path, ThemeColorValues themeColor) {
            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Run run = wordDocument.MainDocumentPart!.Document.Body!.Descendants<Run>().First();
            run.RunProperties ??= new RunProperties();
            run.RunProperties.Color = new DocumentFormat.OpenXml.Wordprocessing.Color {
                ThemeColor = themeColor
            };
            wordDocument.MainDocumentPart.Document.Save();
        }

        private static void SetFirstRunCharacterStyle(string path, string styleId) {
            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Run run = wordDocument.MainDocumentPart!.Document.Body!.Descendants<Run>().First();
            run.RunProperties ??= new RunProperties();
            run.RunProperties.RunStyle = new RunStyle { Val = styleId };
            wordDocument.MainDocumentPart.Document.Save();
        }

        private static void SetComparisonStyleThemeColor(string path, ThemeColorValues themeColor) {
            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Style style = wordDocument.MainDocumentPart!.StyleDefinitionsPart!.Styles!
                .Elements<Style>()
                .Single(item => string.Equals(item.StyleId?.Value, "OfficeIMOEffectiveBase", StringComparison.Ordinal));
            style.StyleRunProperties ??= new StyleRunProperties();
            style.StyleRunProperties.Color = new DocumentFormat.OpenXml.Wordprocessing.Color { ThemeColor = themeColor };
            wordDocument.MainDocumentPart.StyleDefinitionsPart.Styles.Save();
        }

        private static void SetDocDefaultsThemeFont(string path, ThemeFontValues themeFont) {
            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Styles styles = wordDocument.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            styles.DocDefaults ??= new DocDefaults();
            RunPropertiesDefault runDefaults = styles.DocDefaults.RunPropertiesDefault
                ?? styles.DocDefaults.AppendChild(new RunPropertiesDefault());
            RunPropertiesBaseStyle runProperties = runDefaults.RunPropertiesBaseStyle
                ?? runDefaults.AppendChild(new RunPropertiesBaseStyle());
            runProperties.RunFonts = new RunFonts { AsciiTheme = themeFont, HighAnsiTheme = themeFont };
            styles.Save();
        }

        private static void SetDefaultParagraphStyleThemeColor(string path, ThemeColorValues themeColor) {
            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            Styles styles = wordDocument.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            Style style = styles.Elements<Style>().First(item =>
                item.Type?.Value == StyleValues.Paragraph && item.Default?.Value == true);
            style.StyleRunProperties ??= new StyleRunProperties();
            style.StyleRunProperties.Color = new DocumentFormat.OpenXml.Wordprocessing.Color { ThemeColor = themeColor };
            styles.Save();
        }

        private static void CreateDocumentWithStyleInheritedNumbering(string path) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Style-numbered paragraph");
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
            Styles styles = mainPart.StyleDefinitionsPart!.Styles!;
            styles.Append(new Style(
                new StyleName { Val = "OfficeIMO Style Numbering" },
                new StyleParagraphProperties(
                    new NumberingProperties(
                        new NumberingLevelReference { Val = 0 },
                        new NumberingId { Val = 1 }))) {
                Type = StyleValues.Paragraph,
                StyleId = "OfficeIMOStyleNumbering",
                CustomStyle = true
            });
            styles.Save();

            Paragraph paragraph = mainPart.Document.Body!.Elements<Paragraph>().First();
            paragraph.ParagraphProperties = new ParagraphProperties(
                new ParagraphStyleId { Val = "OfficeIMOStyleNumbering" });
            mainPart.Document.Save();
        }

        private static void CreateDocumentWithDefaultEffectsNumbering(string path) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Default style-numbered paragraph");
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
            Style regularDefault = mainPart.StyleDefinitionsPart!.Styles!.Elements<Style>().First(style =>
                style.Type?.Value == StyleValues.Paragraph && style.Default?.Value == true);
            string defaultStyleId = regularDefault.StyleId?.Value ?? "Normal";
            StylesWithEffectsPart effectsPart = mainPart.StylesWithEffectsPart ?? mainPart.AddNewPart<StylesWithEffectsPart>();
            effectsPart.Styles = new Styles(new Style(
                new StyleParagraphProperties(
                    new NumberingProperties(
                        new NumberingLevelReference { Val = 0 },
                        new NumberingId { Val = 1 }))) {
                Type = StyleValues.Paragraph,
                StyleId = defaultStyleId,
                Default = true
            });
            effectsPart.Styles.Save();
        }

        private static void CreateDocumentWithComparisonTableStyle(string path, bool includeConditionalBaseStyle) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Styled cell";
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
            Styles styles = mainPart.StyleDefinitionsPart!.Styles!;
            var baseStyle = new Style(new StyleName { Val = "OfficeIMO Table Base" }) {
                Type = StyleValues.Table,
                StyleId = "OfficeIMOTableBase",
                CustomStyle = true
            };
            if (includeConditionalBaseStyle) {
                baseStyle.Append(new TableStyleProperties(
                    new TableStyleConditionalFormattingTableCellProperties(
                        new Shading { Fill = "D9EAF7" })) {
                    Type = TableStyleOverrideValues.FirstRow
                });
            }
            styles.Append(baseStyle);
            styles.Append(new Style(
                new StyleName { Val = "OfficeIMO Table Derived" },
                new BasedOn { Val = "OfficeIMOTableBase" }) {
                Type = StyleValues.Table,
                StyleId = "OfficeIMOTableDerived",
                CustomStyle = true
            });
            styles.Save();

            Table table = mainPart.Document.Body!.Elements<Table>().Single();
            table.TableProperties ??= new TableProperties();
            table.TableProperties.TableStyle = new TableStyle { Val = "OfficeIMOTableDerived" };
            mainPart.Document.Save();
        }

        private static void CreateDocumentWithDefaultConditionalTableStyle(string path) {
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Default styled cell";
                document.Save();
            }

            using WordprocessingDocument wordDocument = WordprocessingDocument.Open(path, true);
            MainDocumentPart mainPart = wordDocument.MainDocumentPart!;
            Styles styles = mainPart.StyleDefinitionsPart!.Styles!;
            Style defaultTableStyle = styles.Elements<Style>().First(style =>
                style.Type?.Value == StyleValues.Table && style.Default?.Value == true);
            defaultTableStyle.Append(new TableStyleProperties(
                new TableStyleConditionalFormattingTableCellProperties(
                    new Shading { Fill = "D9EAF7" })) {
                Type = TableStyleOverrideValues.FirstRow
            });
            styles.Save();

            Table table = mainPart.Document.Body!.Elements<Table>().Single();
            table.TableProperties?.TableStyle?.Remove();
            mainPart.Document.Save();
        }
    }
}
