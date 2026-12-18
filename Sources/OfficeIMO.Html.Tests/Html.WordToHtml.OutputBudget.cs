using OfficeIMO.Word.OpenXml;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_WordToHtml_ReferencedNotesReserveContentBeforeDomConstruction(bool footnote) {
            using WordDocument document = WordDocument.Create();
            WordParagraph source = document.AddParagraph("Reference");
            if (footnote) source.AddFootnote(new string('x', 16_384));
            else source.AddEndnote(new string('x', 16_384));
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096,
                IncludeFootnotes = true,
                IncludeEndnotes = true
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.StartsWith(footnote ? "Footnote:" : "Endnote:", HtmlWordLimitSource.Of(exception), StringComparison.Ordinal);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_WordToHtml_NotesDoNotReserveRevisionContentOmittedFromOriginalView(bool footnote) {
            using WordDocument document = WordDocument.Create();
            WordParagraph source = document.AddParagraph("Reference");
            WordParagraph reference = footnote ? source.AddFootnote("Visible").Paragraph : source.AddEndnote("Visible").Paragraph;
            WordParagraph note = footnote ? reference.Footnote!.Paragraphs!.Skip(1).First() :
                reference.Endnote!.Paragraphs!.Skip(1).First();
            note.AddInsertedText(new string('x', 16_384), "Reviewer");
            var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096,
                IncludeFootnotes = true,
                IncludeEndnotes = true,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Original
            });
            Assert.True(result.Succeeded);
            Assert.Contains("Visible", result.RequireValue(), StringComparison.Ordinal);
            Assert.DoesNotContain(new string('x', 256), result.RequireValue(), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_OriginalViewExcludesInsertedRevisionTextFromOutputBudget() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Visible content").AddInsertedText(new string('x', 16_384), "Reviewer");
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Original
            };

            HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(options);

            Assert.True(result.Succeeded);
            Assert.Contains("Visible content", result.RequireValue(), StringComparison.Ordinal);
            Assert.DoesNotContain(new string('x', 256), result.RequireValue(), StringComparison.Ordinal);
            Assert.Contains(result.Report.Diagnostics, diagnostic =>
                diagnostic.Code == "tracked-revisions-projected" &&
                diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetStopsEmptyParagraphsBeforeDomConstruction() {
            using WordDocument document = WordDocument.Create();
            for (int index = 0; index < 1024; index++) {
                document.AddParagraph();
            }
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 512
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("GeneratedElement:p", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetCombinesContentAndElementConstruction() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph(new string('x', 512));
            for (int index = 0; index < 500; index++) {
                document.AddParagraph();
            }
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.StartsWith("GeneratedElement:", HtmlWordLimitSource.Of(exception), StringComparison.Ordinal);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetCountsHtmlEscapingBeforeDomConstruction() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph(new string('&', 1024));
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4500
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Contains("document.xml", HtmlWordLimitSource.Of(exception), StringComparison.OrdinalIgnoreCase);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesGeneratedRunAttributesBeforeDomAssignment() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            for (int index = 0; index < 64; index++) {
                paragraph.AddText("x").FontSize(global::OfficeIMO.OfficeLength.Points(12));
            }
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = expected.Length - 1
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("RunFormatting:font-size", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetExcludesOpenXmlOnlyTextAttributes() {
            using WordDocument document = WordDocument.Create();
            for (int index = 0; index < 256; index++) {
                document.AddParagraph().Edit(xml => xml.Append(
                    new Run(new Text(" value ") { Space = SpaceProcessingModeValues.Preserve })));
            }
            var unboundedOptions = new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } };
            string expected = document.ConvertToHtmlWithEvidence(unboundedOptions).RequireValue();

            HtmlTextConversionResult bounded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = expected.Length
            });

            Assert.True(bounded.Succeeded);
            Assert.Equal(expected, bounded.RequireValue());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_OutputBudgetReservesCollapsedCodeSeparatorsBeforeMaterialization(bool insideTable) {
            using WordDocument document = WordDocument.Create();
            if (insideTable) {
                WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];
                for (int index = 0; index < 8192; index++) {
                    cell.AddParagraph().StyleId("HTMLPreformatted");
                }
            } else {
                for (int index = 0; index < 8192; index++) {
                    document.AddParagraph().StyleId("HTMLPreformatted");
                }
            }

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    IncludeParagraphClasses = false,
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("CodeBlockSeparators", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesEncodedDocumentMetadataBeforeDomConstruction() {
            using WordDocument document = WordDocument.Create();
            document.Properties.Title = new string('&', 1024);
            document.AddParagraph("Visible content");

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4500
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("DocumentMetadata:title", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesCompleteAttributeSyntaxBeforeDomAssignment() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Visible content");
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 2500
            };
            options.AdditionalMetaTags.Add(new WordHtmlMetaTag(new string('x', 4096), string.Empty));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("AdditionalMeta:name", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesSectionMetadataBeforeDomAssignment() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("First section");
            for (int index = 1; index < 32; index++) {
                document.AddSection(WordSectionBreakType.NextPage).AddParagraph("Section " + index);
            }
            foreach (WordSection section in document.Sections) {
                section.PageSetup.Orientation = OfficePageOrientation.Landscape;
                section.PageSetup.Size.PaperSize = WordPaperSize.Letter;
                section.PageSetup.Margins.Top = global::OfficeIMO.OfficeLength.Points(72D);
                section.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(60D);
                section.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points(36D);
                section.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(54D);
            }

            string withoutMetadata = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();
            string withMetadata = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                IncludeSectionMetadata = true
            }).RequireValue();
            long limit = withoutMetadata.Length + ((withMetadata.Length - withoutMetadata.Length) / 2L);

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    IncludeSectionMetadata = true,
                    MaxOutputCharacters = limit
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.StartsWith("SectionMetadata:", HtmlWordLimitSource.Of(exception), StringComparison.Ordinal);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesGeneratedStyleCssBeforeDomAssignment() {
            using WordDocument document = WordDocument.Create();
            const string styleId = "BudgetedStyle";
            WordPartXml.EditStyles(document, partXml => partXml.Append(
                new Style(
                    new StyleRunProperties(
                        new RunFonts { Ascii = new string('A', 8192) })) {
                    Type = StyleValues.Paragraph,
                    StyleId = styleId
                }));
            document.AddParagraph("Styled content").StyleId(styleId);

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    IncludeParagraphClasses = true,
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("GeneratedStyleCss", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesRelationshipBackedHyperlinkBeforeDomAssignment() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddHyperlink(
                "bounded link",
                new Uri("https://example.test/" + new string('a', 8192), UriKind.Absolute));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("Hyperlink:href", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetCombinesEarlyImageAndLaterElements() {
            using WordDocument document = WordDocument.Create();
            string assetPath = Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");
            document.AddParagraph().AddImage(assetPath, OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            for (int index = 0; index < 800; index++) {
                document.AddParagraph();
            }
            long imageBytes = new FileInfo(assetPath).Length;
            long imageDataUriCharacters = "data:image/png;base64,".Length + ((imageBytes + 2L) / 3L) * 4L;
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = imageDataUriCharacters + 4096L
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.StartsWith("GeneratedElement:", HtmlWordLimitSource.Of(exception), StringComparison.Ordinal);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetStopsEmptyDropDownOptionsBeforeDomConstruction() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddDropDownList(
                Enumerable.Range(0, 256).Select(index => "Item" + index).ToArray());
            var options = new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesDistinctDropDownValueAndDisplayText() {
            using WordDocument document = WordDocument.Create();
            WordDropDownList dropDown = document.AddParagraph().AddDropDownList(new[] { "placeholder" });
            var item = dropDown.Node.WChild("sdtPr").WChild("dropDownList")
                .WElements("listItem")
                .Single();
            item.SetAttribute(WordXml.W, "value", "short");
            item.SetAttribute(WordXml.W, "displayText", new string('&', 1024));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("DropDownOption:display-text", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_ComboBoxPreservesDistinctValueAndDisplayText() {
            using WordDocument document = WordDocument.Create();
            WordComboBox comboBox = document.AddParagraph().AddComboBox(new[] { "placeholder" });
            var item = comboBox.Node.WChild("sdtPr").WChild("comboBox")
                .WElements("listItem")
                .Single();
            item.SetAttribute(WordXml.W, "value", "internal-id");
            item.SetAttribute(WordXml.W, "displayText", "Visible label");

            string html = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            Assert.Contains("value=\"Visible label\"", html, StringComparison.Ordinal);
            Assert.Contains("data-word-value=\"internal-id\"", html, StringComparison.Ordinal);
            Assert.Contains("label=\"Visible label\"", html, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesGeneratedListDefinitionCss() {
            using WordDocument document = WordDocument.Create();
            for (int index = 0; index < 64; index++) {
                WordList list = document.AddList(WordListStyle.Numbered);
                list.Numbering.Levels[0].IndentStart = global::OfficeIMO.OfficeLength.Points((720 + index) / 20D);
                list.AddItem("Item " + index);
            }
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                IncludeListDefinitions = true
            }).RequireValue();

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    IncludeListDefinitions = true,
                    MaxOutputCharacters = expected.Length - 1
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("GeneratedListDefinitionCss", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesComboBoxDisplayText() {
            using WordDocument document = WordDocument.Create();
            WordComboBox comboBox = document.AddParagraph().AddComboBox(new[] { "placeholder" });
            var item = comboBox.Node.WChild("sdtPr").WChild("comboBox")
                .WElements("listItem")
                .Single();
            item.SetAttribute(WordXml.W, "value", "short");
            item.SetAttribute(WordXml.W, "displayText", new string('&', 1024));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4096
            }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("ComboBoxOption:value", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Theory]
        [InlineData("png")]
        [InlineData("svg")]
        public void Test_WordToHtml_OutputBudgetReservesExternalImageSource(string extension) {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddLinkedImage(new Uri("https://example.test/" + new string ('a', 8192) + "/image." + extension), OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 6_000
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("Image:src", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesRepeatedCommentReferenceMetadata() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Reviewed text");
            paragraph.AddComment("Review note", new string('&', 256), "AB");
            WordComment comment = Assert.Single(document.Comments);
            for (int index = 0; index < 8; index++) {
                paragraph.Edit(xml => xml.Append(new Run(new CommentReference { Id = comment.Id })));
            }

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    IncludeComments = true,
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("CommentReference:title", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetUsesSerializedVoidElementSize() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            for (int index = 0; index < 200; index++) paragraph.AddBreak();
            var unboundedOptions = new WordHtmlExportOptions { DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None } };
            string expected = document.ConvertToHtmlWithEvidence(unboundedOptions).RequireValue();

            HtmlTextConversionResult bounded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = expected.Length + 16
            });

            Assert.True(bounded.Succeeded);
            Assert.Equal(expected, bounded.RequireValue());
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetExcludesFieldInstructionsThatAreNotRendered() {
            using WordDocument document = WordDocument.Create();
            string largeInstruction = " QUOTE \"" + new string('x', 8192) + "\" ";
            document.AddParagraph().Edit(xml => xml.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(largeInstruction) { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("Complex cached result")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            document.AddParagraph().Edit(xml => xml.Append(
                new SimpleField(new Run(new Text("Simple cached result"))) { Instruction = largeInstruction }));

            HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = 4096
            });

            Assert.True(result.Succeeded);
            Assert.Contains("Complex cached result", result.RequireValue(), StringComparison.Ordinal);
            Assert.DoesNotContain(new string('x', 128), result.RequireValue(), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetExcludesDisabledRunFontAttributes() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.Edit(xml => xml.Append(new Run(
                new RunProperties(new RunFonts { Ascii = new string('x', 8192) }),
                new Text("Visible content"))));

            HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                IncludeFontStyles = false,
                MaxOutputCharacters = 4096
            });

            Assert.True(result.Succeeded);
            Assert.Contains("Visible content", result.RequireValue(), StringComparison.Ordinal);
            Assert.DoesNotContain("font-family", result.RequireValue(), StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetCombinesRepeatedCallerFontStyles() {
            using WordDocument document = WordDocument.Create();
            // Heading CSS names its own font, so every heading run repeats the caller's font.
            WordParagraph paragraph = document.AddParagraph();
            paragraph.Style = WordParagraphStyle.Heading1;
            for (int index = 0; index < 12; index++) {
                paragraph.Edit(xml => xml.Append(new Run(
                    new RunProperties(new Bold()),
                    new Text("x"))));
            }
            var options = new WordHtmlExportOptions {
                FontFamily = new string('F', 512),
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                IncludeFontStyles = true,
                MaxOutputCharacters = 4096
            };

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(
                () => document.ConvertToHtmlWithEvidence(options));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("RunFontStyle", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetCountsSharedHeaderForEveryExportedSection() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Body");
            WordSection firstSection = document.Sections[0];
            firstSection.PageSetup.Header
                .AddParagraph(new string('H', 1024));
            string relationshipId = WordPartXml.SectionProperties(firstSection)
                .GetFirstChild<HeaderReference>()!.Id!;
            for (int index = 0; index < 8; index++) {
                WordSection section = document.AddSection(WordSectionBreakType.NextPage);
                WordPartXml.EditSectionProperties(section, xml => xml.InsertAt(new HeaderReference {
                    Type = HeaderFooterValues.Default,
                    Id = relationshipId
                }, 0));
                section.Headers.Default = firstSection.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
                section.AddParagraph("Section " + index);
            }

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    IncludeHeadersAndFooters = true,
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 5_000
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.StartsWith("HeaderFooter:header:default:section-", HtmlWordLimitSource.Of(exception), StringComparison.Ordinal);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetCountsGeneratedHeaderAttributesPerSection() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Body");
            WordSection firstSection = document.Sections[0];
            WordParagraph headerParagraph = firstSection
                .PageSetup.Header
                .AddParagraph();
            headerParagraph.Edit(xml => xml.Append(new Run(
                new RunProperties(new RunFonts { Ascii = new string('F', 2048) }),
                new Text("Header"))));
            string relationshipId = WordPartXml.SectionProperties(firstSection)
                .GetFirstChild<HeaderReference>()!.Id!;
            for (int index = 0; index < 2; index++) {
                WordSection section = document.AddSection(WordSectionBreakType.NextPage);
                WordPartXml.EditSectionProperties(section, xml => xml.InsertAt(new HeaderReference {
                    Type = HeaderFooterValues.Default,
                    Id = relationshipId
                }, 0));
                section.Headers.Default = firstSection.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
                section.AddParagraph("Section " + index);
            }

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    IncludeHeadersAndFooters = true,
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    IncludeFontStyles = true,
                    MaxOutputCharacters = 5_000
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("RunFontStyle", HtmlWordLimitSource.Of(exception));
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetBoundsEquationLabelBeforeMaterialization() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(xml => xml.Append(
                new M.OfficeMath(new M.Run(new M.Text(new string('&', 4096))))));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Equal("EquationAriaLabel", HtmlWordLimitSource.Of(exception));
            Assert.Equal(4096, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
            Assert.Equal($"Actual={exception.Actual}; Limit={exception.Limit}; Source=EquationAriaLabel", exception.Detail);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetDoesNotRetainReplacedEquationFieldText() {
            using WordDocument document = WordDocument.Create();
            string cachedResult = new string('x', 4096);
            document.AddParagraph().Edit(xml => xml.Append(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" EQ \\f(a,b) ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text(cachedResult)),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            HtmlTextConversionResult bounded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = expected.Length + 512
            });

            Assert.True(bounded.Succeeded);
            Assert.Equal(expected, bounded.RequireValue());
            Assert.Equal(2, bounded.RequireValue().Split(
                new[] { cachedResult },
                StringSplitOptions.None).Length - 1);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesRepeatedFootnoteReferenceMetadata() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("Notes");
            WordParagraph reference = paragraph.AddFootnote("shared note").Paragraph;
            for (int index = 0; index < 256; index++) {
                paragraph.Edit(xml => xml.Append(reference.RunXml()!.CloneNode(true)));
            }

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    IncludeFootnotes = true,
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 10_000
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.True(
                HtmlWordLimitSource.Of(exception).StartsWith("FootnoteReference:", StringComparison.Ordinal) ||
                HtmlWordLimitSource.Of(exception) is "GeneratedElement:sup" or "GeneratedElement:a",
                "The repeated footnote output exceeded the budget at " + HtmlWordLimitSource.Of(exception) + ".");
            Assert.True(exception.Actual > exception.Limit);
        }
    }
}
