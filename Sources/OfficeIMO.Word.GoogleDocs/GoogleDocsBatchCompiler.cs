using OfficeIMO.GoogleWorkspace;
using OfficeIMO.Drawing;
using OfficeIMO.Word;

namespace OfficeIMO.Word.GoogleDocs {
    internal static class GoogleDocsBatchCompiler {
        internal static GoogleDocsBatch Build(WordDocument document, GoogleDocsSaveOptions options,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            var plan = GoogleDocsPlanBuilder.Build(document, options);
            var report = plan.Report;
            using WordDocument? filled = document.CreateSnapshotWithPropertyFields();
            var snapshot = (filled ?? document).InspectForConversion(WordContentControlExpansion.Pictures,
                equations: options.UnsupportedFeatures.Equations != UnsupportedFeatureMode.Skip);
            var title = ResolveTitle(document, snapshot, options);
            var batch = new GoogleDocsBatch(title, plan, report, snapshot);

            bool sectionsNoticeAdded = false;
            bool listNoticeAdded = false;
            bool styleNoticeAdded = false;
            bool imageNoticeAdded = false;
            bool footnoteNoticeAdded = false;
            bool tableNoticeAdded = false;
            bool tableMergeNoticeAdded = false;
            bool bookmarkNoticeAdded = false;
            bool capsNoticeAdded = false;
            bool lineSpacingNoticeAdded = false;
            bool tabStopNoticeAdded = false;
            bool sectionLayoutNoticeAdded = false;

            for (int sectionIndex = 0; sectionIndex < snapshot.Sections.Count; sectionIndex++) {
                var section = snapshot.Sections[sectionIndex];

                if (!sectionsNoticeAdded && snapshot.Sections.Count > 1) {
                    report.Add(
                        OfficeDiagnosticSeverity.Information,
                        "Sections",
                        "Multiple Word sections are preserved as distinct scopes in the neutral Google Docs batch, and paragraph-led sections can now be translated into native Google Docs section breaks.");
                    sectionsNoticeAdded = true;
                }

                if ((section.HeaderCount > 0 || section.FooterCount > 0 || section.DifferentFirstPage || section.DifferentOddAndEvenPages)
                    && section.Index > 0) {
                    report.Add(
                        OfficeDiagnosticSeverity.Information,
                        "HeadersAndFooters",
                        "Word section header/footer metadata is preserved in the snapshot. Default segments are created natively; first-page and even-page segments remain explicit fidelity diagnostics because their Google Docs IDs are read-only.");
                }

                AddSegment(batch, report, section.Index, section.DefaultHeader);
                AddSegment(batch, report, section.Index, section.DefaultFooter);
                AddSegment(batch, report, section.Index, section.FirstHeader);
                AddSegment(batch, report, section.Index, section.FirstFooter);
                AddSegment(batch, report, section.Index, section.EvenHeader);
                AddSegment(batch, report, section.Index, section.EvenFooter);

                for (int elementIndex = 0; elementIndex < section.Elements.Count; elementIndex++) {
                    var element = section.Elements[elementIndex];
                    if (element is WordParagraphInfo paragraph) {
                        bool startsNewSectionBefore = section.Index > 0
                            && elementIndex == 0
                            && !string.IsNullOrWhiteSpace(section.SectionBreakType);

                        if (!listNoticeAdded && paragraph.IsListItem) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "Lists",
                                "Word list semantics now flow into the neutral Google Docs batch with ordered-vs-bulleted classification, which gives the execution layer enough information to emit native Google Docs list requests.");
                            listNoticeAdded = true;
                        }

                        if (section.Index > 0
                            && elementIndex == 0
                            && !string.IsNullOrWhiteSpace(section.SectionBreakType)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "SectionBreaks",
                                "Word section breaks that start with a paragraph can now be emitted as native Google Docs insertSectionBreak requests.");
                        }

                        if (!styleNoticeAdded && HasFormatting(paragraph)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "TextStyles",
                                "Paragraph and run formatting are preserved in the neutral Google Docs batch so a later execution layer can translate them to updateParagraphStyle and updateTextStyle requests.");
                            styleNoticeAdded = true;
                        }

                        if (!capsNoticeAdded && paragraph.RunsWithFieldResults.Any(run => run.Capitalization == OfficeCapitalization.AllCaps)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "TextStyles",
                                "Word all-caps styling is materialized by uppercasing the affected run text because Google Docs has no all-caps text-style field.",
                                code: "DOCS.TEXT.ALL_CAPS_FLATTENED",
                                action: TranslationAction.Flatten);
                            capsNoticeAdded = true;
                        }

                        if (!lineSpacingNoticeAdded && paragraph.LineSpacingValue.HasValue && !CanMapLineSpacing(paragraph)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Warning,
                                "ParagraphStyles",
                                "Some Word line spacing rules still do not have a dependable Google Docs approximation. Unsupported rules remain a dedicated follow-up slice.");
                            lineSpacingNoticeAdded = true;
                        }

                        if (paragraph.LineSpacingValue.HasValue
                            && CanMapLineSpacing(paragraph)
                            && paragraph.LineSpacing?.Rule != OfficeLineSpacingRule.Multiple) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "ParagraphStyles",
                                "Word Exact and AtLeast line spacing are now exported as Google Docs lineSpacing approximations based on the Word line-height value.");
                        }

                        if (!tabStopNoticeAdded && paragraph.TabStops.Count > 0) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "ParagraphStyles",
                                paragraph.TabStops.Any(tabStop => tabStop.Leader != WordTabLeader.None)
                                    ? "Word tab stops are emitted natively and tab leaders are materialized as leader characters because Google Docs has no leader-style property."
                                    : "Word tab stops are emitted as native Google Docs paragraph tabStops.",
                                code: "DOCS.PARAGRAPH.TAB_STOPS",
                                action: paragraph.TabStops.Any(tabStop => tabStop.Leader != WordTabLeader.None)
                                    ? TranslationAction.Flatten
                                    : TranslationAction.Preserve);
                            tabStopNoticeAdded = true;
                        }

                        if (!imageNoticeAdded && paragraph.RunsWithFieldResults.Any(run => run.InlineImage != null)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "InlineImages",
                                "Inline Word images are preserved in the neutral Google Docs batch and can now be materialized as native Google Docs inline images through the exporter pipeline.");
                            imageNoticeAdded = true;
                        }

                        if (!footnoteNoticeAdded && paragraph.RunsWithFieldResults.Any(run => run.Footnote != null || run.Endnote != null)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "Footnotes",
                                "Word footnotes are preserved in the neutral Google Docs batch and can now be emitted as native Google Docs footnotes for body paragraphs.");
                            footnoteNoticeAdded = true;
                        }

                        if (!bookmarkNoticeAdded && (!string.IsNullOrWhiteSpace(paragraph.BookmarkName) || paragraph.RunsWithFieldResults.Any(run => !string.IsNullOrWhiteSpace(run.HyperlinkAnchor)))) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "Bookmarks",
                                "Word paragraph bookmarks are preserved in the neutral Google Docs batch and can now be emitted as native Google Docs named ranges in body flow, header/footer segments, footnotes, and replayed table cells. Internal anchor links remain preserved for a dedicated follow-up linking slice.");
                            bookmarkNoticeAdded = true;
                        }

                        batch.Add(new GoogleDocsInsertParagraphRequest {
                            SectionIndex = sectionIndex,
                            ElementIndex = elementIndex,
                            SectionStyle = elementIndex == 0 ? ConvertSectionStyle(section) : null,
                            Paragraph = ConvertParagraph(paragraph, startsNewSectionBefore, section.SectionBreakType),
                        });

                        if (!sectionLayoutNoticeAdded && elementIndex == 0 && HasSectionLayout(section)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "Sections",
                                "Word section page size and supported margins are now preserved in the neutral Google Docs batch so the exporter can emit native updateSectionStyle requests.");
                            sectionLayoutNoticeAdded = true;
                        }
                    } else if (element is WordTableInfo table) {
                        bool startsNewSectionBefore = section.Index > 0
                            && elementIndex == 0
                            && !string.IsNullOrWhiteSpace(section.SectionBreakType);

                        if (startsNewSectionBefore) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "SectionBreaks",
                                "Word section breaks that start with a table can now be emitted as native Google Docs insertSectionBreak requests before the leading table block.");
                        }

                        if (!tableNoticeAdded) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "Tables",
                                "Word table structure is now compiled into a neutral Google Docs table model, which gives the export path a real foundation beyond planning-only analysis.");
                            tableNoticeAdded = true;
                        }

                        if (!tableMergeNoticeAdded && (table.HasHorizontalMerges || table.HasVerticalMerges)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "TableMerges",
                                "Merged Word table cells are preserved in the neutral Google Docs batch and can now be replayed through native Google Docs mergeTableCells requests.");
                            tableMergeNoticeAdded = true;
                        }

                        batch.Add(new GoogleDocsInsertTableRequest {
                            SectionIndex = sectionIndex,
                            ElementIndex = elementIndex,
                            SectionStyle = elementIndex == 0 ? ConvertSectionStyle(section) : null,
                            Table = ConvertTable(table),
                            StartsNewSectionBefore = startsNewSectionBefore,
                            SectionBreakType = section.SectionBreakType,
                        });

                        if (!sectionLayoutNoticeAdded && elementIndex == 0 && HasSectionLayout(section)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Information,
                                "Sections",
                                "Word section page size and supported margins are now preserved in the neutral Google Docs batch so the exporter can emit native updateSectionStyle requests.");
                            sectionLayoutNoticeAdded = true;
                        }
                    }
                }
            }

            AppendExecutedFallbacks(document, options, batch, cancellationToken);

            return batch;
        }

        private static void AppendExecutedFallbacks(WordDocument document,
            GoogleDocsSaveOptions options,
            GoogleDocsBatch batch,
            CancellationToken cancellationToken) {
            int targetSectionIndex = Math.Max(0, batch.Plan.SectionCount - 1);
            int fallbackElementIndex = batch.Requests
                .Where(request => request.SectionIndex == targetSectionIndex)
                .Select(request => request.ElementIndex)
                .DefaultIfEmpty(-1)
                .Max() + 1;
            // Under LossPolicy.Fail nothing is flattened or rasterized: the content is refused, or skipped when its code is accepted.
            if (options.LossPolicy == OfficeLossPolicy.Fail) return;
            var flattened = new List<string>();
            AddFallbackName(flattened, options.UnsupportedFeatures.FloatingContent, batch.Plan.ShapeCount + batch.Plan.TextBoxCount, "floating shapes/text boxes");
            AddFallbackName(flattened, options.UnsupportedFeatures.Charts, batch.Plan.ChartCount, "charts");
            AddFallbackName(flattened, options.UnsupportedFeatures.SmartArt, batch.Plan.SmartArtCount, "SmartArt");
            AddFallbackName(flattened, options.UnsupportedFeatures.ContentControls,
                batch.Plan.StructuredDocumentTagCount + batch.Plan.CheckBoxCount + batch.Plan.DatePickerCount + batch.Plan.DropDownListCount + batch.Plan.ComboBoxCount,
                "content controls");
            AddFallbackName(flattened, options.UnsupportedFeatures.EmbeddedObjects, batch.Plan.EmbeddedObjectCount, "embedded objects");
            AddFallbackName(flattened, options.UnsupportedFeatures.Watermarks, batch.Plan.WatermarkCount, "watermarks");
            if (flattened.Count > 0) {
                string text = "[OfficeIMO flattened unsupported Word content: " + string.Join(", ", flattened) + "]";
                var paragraph = new GoogleDocsParagraph { Text = text };
                paragraph.AddRun(new GoogleDocsParagraphRun { Text = text, Italic = true });
                batch.Add(new GoogleDocsInsertParagraphRequest { SectionIndex = targetSectionIndex, ElementIndex = fallbackElementIndex++, Paragraph = paragraph });
            }

            bool rasterize = HasRasterizedFallback(options.UnsupportedFeatures, batch.Plan);
            if (!rasterize || options.InlineImageMode != GoogleDocsInlineImageMode.TemporaryPublicDriveLease) return;
            Func<WordDocument, CancellationToken, IReadOnlyList<OfficeImageExportResult>> renderer = options.PageRenderer
                ?? throw new InvalidOperationException("Rasterized Word content needs GoogleDocsSaveOptions.PageRenderer, for example document.ToImages from the OfficeIMO.Word.Pdf package.");
            IReadOnlyList<OfficeImageExportResult> pages = renderer(document, cancellationToken)
                ?? throw new InvalidOperationException("GoogleDocsSaveOptions.PageRenderer returned no pages.");
            var renderedPages = new List<(GoogleDocsParagraph Paragraph, GoogleDocsInlineImage Image)>();
            foreach (OfficeImageExportResult rendered in pages) {
                cancellationToken.ThrowIfCancellationRequested();
                if (rendered == null || rendered.Format != OfficeImageExportFormat.Png)
                    throw new InvalidOperationException("GoogleDocsSaveOptions.PageRenderer must return PNG pages; it returned " +
                        (rendered == null ? "a null page." : rendered.Format + "."));
                int pageNumber = renderedPages.Count + 1;
                var imageParagraph = new GoogleDocsParagraph();
                var inlineImage = new GoogleDocsInlineImage {
                    Bytes = rendered.Bytes,
                    FileName = $"officeimo-word-fallback-page-{pageNumber}.png",
                    ContentType = "image/png",
                    Width = rendered.Width,
                    Height = rendered.Height,
                    IsInline = true,
                };
                imageParagraph.AddRun(new GoogleDocsParagraphRun {
                    Text = string.Empty,
                    InlineImage = inlineImage,
                });
                batch.Add(new GoogleDocsInsertParagraphRequest { SectionIndex = targetSectionIndex, ElementIndex = fallbackElementIndex++, Paragraph = imageParagraph });
                renderedPages.Add((imageParagraph, inlineImage));
            }
            int pageCount = renderedPages.Count;
            for (int pageIndex = 0; pageIndex < pageCount; pageIndex++) {
                renderedPages[pageIndex].Paragraph.Text =
                    $"[Rendered Word fallback page {pageIndex + 1} of {pageCount}]";
                renderedPages[pageIndex].Image.Description =
                    $"Rendered page {pageIndex + 1} of {pageCount} for Word content without a native Google Docs representation.";
            }
            batch.Report.Add(OfficeDiagnosticSeverity.Warning, "RasterFallback", $"Inserted {pageCount} renderer-owned PNG fallback page(s) for unsupported Word content.",
                code: "DOCS.FALLBACK.RENDERED_PAGES", action: TranslationAction.Rasterize, count: pageCount);
        }

        private static void AddFallbackName(ICollection<string> names, UnsupportedFeatureMode mode, int count, string name) {
            if (count > 0 && mode == UnsupportedFeatureMode.Flatten) names.Add($"{count} {name}");
        }

        private static bool HasRasterizedFallback(GoogleDocsUnsupportedFeatureOptions options, GoogleDocsTranslationPlan plan) {
            return (plan.ShapeCount + plan.TextBoxCount > 0 && options.FloatingContent == UnsupportedFeatureMode.Rasterize)
                || (plan.ChartCount > 0 && options.Charts == UnsupportedFeatureMode.Rasterize)
                || (plan.SmartArtCount > 0 && options.SmartArt == UnsupportedFeatureMode.Rasterize)
                || (plan.StructuredDocumentTagCount + plan.CheckBoxCount + plan.DatePickerCount + plan.DropDownListCount + plan.ComboBoxCount > 0 && options.ContentControls == UnsupportedFeatureMode.Rasterize)
                || (plan.EmbeddedObjectCount > 0 && options.EmbeddedObjects == UnsupportedFeatureMode.Rasterize)
                || (plan.WatermarkCount > 0 && options.Watermarks == UnsupportedFeatureMode.Rasterize)
                || (plan.EquationCount > 0 && options.Equations == UnsupportedFeatureMode.Rasterize);
        }

        private static void AddSegment(
            GoogleDocsBatch batch,
            TranslationReport report,
            int sectionIndex,
            WordHeaderFooterInfo? source) {
            if (source == null || source.Elements.Count == 0) {
                return;
            }

            var segment = new GoogleDocsSegment {
                SectionIndex = sectionIndex,
                Kind = source.Kind,
                Variant = source.Variant,
                TableCount = source.TableCount,
            };

            foreach (var element in source.Elements) {
                switch (element) {
                    case WordParagraphInfo paragraph:
                        segment.AddRequest(new GoogleDocsInsertParagraphRequest {
                            SectionIndex = sectionIndex,
                            ElementIndex = element.Order,
                            Paragraph = ConvertParagraph(paragraph),
                        });
                        break;
                    case WordTableInfo table:
                        segment.AddRequest(new GoogleDocsInsertTableRequest {
                            SectionIndex = sectionIndex,
                            ElementIndex = element.Order,
                            Table = ConvertTable(table),
                        });
                        break;
                }
            }

            if (source.TableCount > 0 && string.Equals(source.Variant, "default", StringComparison.OrdinalIgnoreCase)) {
                report.Add(
                    OfficeDiagnosticSeverity.Information,
                    "HeadersAndFooters",
                    $"A {source.Kind} {source.Variant} segment contains {source.TableCount} table block(s); the Google Docs exporter now replays simple header/footer tables using the same staged insertion and cell-fill path as body tables.");
            }

            if (!string.Equals(source.Variant, "default", StringComparison.OrdinalIgnoreCase)) {
                report.Add(
                    OfficeDiagnosticSeverity.Warning,
                    "HeadersAndFooters",
                    $"Skipped the {source.Variant} {source.Kind} in section {sectionIndex + 1} because the Google Docs API only creates DEFAULT header/footer segments; first-page and even-page segment IDs are read-only.",
                    path: $"section/{sectionIndex + 1}/{source.Variant}-{source.Kind}",
                    code: "DOCS.HEADER_FOOTER.VARIANT_UNSUPPORTED",
                    action: TranslationAction.Skip);
            }

            batch.AddSegment(segment);
        }

        private static string ResolveTitle(WordDocument document, WordDocumentInfo snapshot, GoogleDocsSaveOptions options) {
            if (!string.IsNullOrWhiteSpace(options.Title)) {
                return options.Title!;
            }

            if (!string.IsNullOrWhiteSpace(snapshot.Title)) {
                return snapshot.Title!;
            }

            if (!string.IsNullOrWhiteSpace(snapshot.FilePath)) {
                return Path.GetFileNameWithoutExtension(snapshot.FilePath);
            }

            if (!string.IsNullOrWhiteSpace(document.FilePath)) {
                return Path.GetFileNameWithoutExtension(document.FilePath);
            }

            return "Document";
        }

        private static bool HasFormatting(WordParagraphInfo paragraph) {
            return !string.IsNullOrWhiteSpace(paragraph.StyleId)
                || paragraph.Alignment.HasValue
                || paragraph.IndentStart.HasValue
                || paragraph.IndentEnd.HasValue
                || paragraph.FirstLineIndent.HasValue
                || paragraph.HangingIndent.HasValue
                || paragraph.SpaceAbove.HasValue
                || paragraph.SpaceBelow.HasValue
                || paragraph.LineSpacingValue.HasValue
                || !string.IsNullOrWhiteSpace(paragraph.ParagraphFillColor?.ToRgbHex())
                || paragraph.LeftBorder != null
                || paragraph.RightBorder != null
                || paragraph.TopBorder != null
                || paragraph.BottomBorder != null
                || paragraph.IsRightToLeft
                || paragraph.KeepWithNext
                || paragraph.KeepLinesTogether
                || paragraph.AvoidWidowAndOrphan
                || paragraph.PageBreakBefore
                || paragraph.TabStops.Count > 0
                || paragraph.RunsWithFieldResults.Any(run =>
                    run.Bold
                    || run.Italic
                    || run.Underline
                    || run.Strikethrough
                    || run.FontSize.HasValue
                    || !string.IsNullOrWhiteSpace(run.FontFamily)
                    || !string.IsNullOrWhiteSpace(run.ResolvedColor?.ToRgbHex()));
        }

        private static bool CanMapLineSpacing(WordParagraphInfo paragraph) {
            return ResolveLineSpacingPercent(paragraph).HasValue;
        }

        private static double? ResolveLineSpacingPercent(WordParagraphInfo paragraph) {
            if (paragraph.LineSpacing is not OfficeLineSpacing spacing) return null;
            // Google Docs has only percentages. Preserve the established 12pt reference-line
            // approximation for physical heights and its existing flattening diagnostic.
            double multiple = spacing.MultipleValue ?? (spacing.Height!.Value.ToPoints() / 12d);
            return multiple > 0 ? Math.Round(multiple * 100d, 2, MidpointRounding.AwayFromZero) : null;
        }

        private static GoogleDocsParagraph ConvertParagraph(
            WordParagraphInfo paragraph,
            bool startsNewSectionBefore = false,
            string? sectionBreakType = null) {
            var converted = new GoogleDocsParagraph {
                Text = paragraph.Text,
                StyleId = paragraph.StyleId,
                StyleName = paragraph.StyleName,
                StartsNewSectionBefore = startsNewSectionBefore,
                SectionBreakType = sectionBreakType,
                IsListItem = paragraph.IsListItem,
                IsOrderedList = paragraph.IsOrderedList,
                ListLevel = paragraph.ListLevel,
                ListStyleName = paragraph.ListStyleName,
                Alignment = paragraph.Alignment?.ToString(),
                IndentStartPoints = paragraph.IndentStart?.ToPoints(),
                IndentEndPoints = paragraph.IndentEnd?.ToPoints(),
                IndentFirstLinePoints = paragraph.FirstLineIndent?.ToPoints() ?? -paragraph.HangingIndent?.ToPoints(),
                SpaceAbovePoints = paragraph.SpaceAbove?.ToPoints(),
                SpaceBelowPoints = paragraph.SpaceBelow?.ToPoints(),
                LineSpacingPercent = ResolveLineSpacingPercent(paragraph),
                ShadingFillColorHex = paragraph.ParagraphFillColor?.ToRgbHex(),
                LeftBorder = ConvertParagraphBorder(paragraph.LeftBorder),
                RightBorder = ConvertParagraphBorder(paragraph.RightBorder),
                TopBorder = ConvertParagraphBorder(paragraph.TopBorder),
                BottomBorder = ConvertParagraphBorder(paragraph.BottomBorder),
                IsRightToLeft = paragraph.IsRightToLeft,
                KeepWithNext = paragraph.KeepWithNext,
                KeepLinesTogether = paragraph.KeepLinesTogether,
                AvoidWidowAndOrphan = paragraph.AvoidWidowAndOrphan,
                PageBreakBefore = paragraph.PageBreakBefore,
                BookmarkName = paragraph.BookmarkName,
                BookmarkId = paragraph.BookmarkId,
            };

            foreach (var run in paragraph.RunsWithFieldResults) {
                string text = run.Capitalization == OfficeCapitalization.AllCaps
                    ? (run.Text ?? string.Empty).ToUpperInvariant()
                    : run.Text ?? string.Empty;
                text = MaterializeTabLeaders(text, paragraph.TabStops);
                converted.AddRun(new GoogleDocsParagraphRun {
                    Text = text,
                    Bold = run.Bold,
                    Italic = run.Italic,
                    Underline = run.Underline,
                    Strikethrough = run.Strikethrough,
                    FontSize = run.FontSize is OfficeLength fontSize ? checked((int)fontSize.ToPoints()) : null,
                    FontFamily = run.FontFamily,
                    ForegroundColorHex = run.ResolvedColor?.ToRgbHex(),
                    HighlightColor = run.Highlight?.ToString(),
                    VerticalTextAlignment = run.Baseline is OfficeTextBaseline baseline and not OfficeTextBaseline.Normal ? baseline.ToString() : null,
                    CapsStyle = run.Capitalization switch {
                        OfficeCapitalization.AllCaps => "Caps",
                        OfficeCapitalization.SmallCaps => "SmallCaps",
                        _ => null,
                    },
                    Link = run.IsHyperlink ? new GoogleDocsLink {
                        Uri = run.HyperlinkUri,
                        Anchor = run.HyperlinkAnchor,
                    } : null,
                    Footnote = run.Footnote != null ? ConvertNote(run.Footnote.ReferenceId, run.Footnote.Paragraphs)
                        // Google Docs has no endnotes; the text stays with its reference as a footnote.
                        : run.Endnote != null ? ConvertNote(run.Endnote.ReferenceId, run.Endnote.Paragraphs)
                        : null,
                    InlineImage = run.InlineImage == null ? null : new GoogleDocsInlineImage {
                        FilePath = run.InlineImage.FilePath,
                        FileName = run.InlineImage.FileName,
                        ContentType = run.InlineImage.ContentType,
                        Bytes = run.InlineImage.Bytes,
                        Description = run.InlineImage.AltText,
                        Title = run.InlineImage.AltTextTitle,
                        Width = run.InlineImage.Width?.ToPixels(),
                        Height = run.InlineImage.Height?.ToPixels(),
                        IsInline = run.InlineImage.IsInline,
                        WrapText = run.InlineImage.WrapText,
                    },
                });
                // A run holds one note, so the second one follows in a run without text.
                if (run.Footnote != null && run.Endnote != null) {
                    converted.AddRun(new GoogleDocsParagraphRun { Footnote = ConvertNote(run.Endnote.ReferenceId, run.Endnote.Paragraphs) });
                }
            }

            foreach (var tabStop in paragraph.TabStops) {
                converted.AddTabStop(new GoogleDocsTabStop {
                    Alignment = tabStop.Alignment.ToString(),
                    Leader = tabStop.Leader.ToString(),
                    OffsetPoints = tabStop.Position.ToPoints(),
                });
            }

            return converted;
        }

        private static string MaterializeTabLeaders(string? text, IReadOnlyList<WordTabStopInfo> tabStops) {
            string value = text ?? string.Empty;
            if (value.IndexOf('\t') < 0 || tabStops == null || tabStops.Count == 0) return value;
            WordTabStopInfo? leader = tabStops.FirstOrDefault(tab => tab.Leader != WordTabLeader.None);
            if (leader == null) return value;
            string fill = leader.Leader == WordTabLeader.Hyphen ? "----"
                : leader.Leader == WordTabLeader.Underscore ? "____"
                : "....";
            return value.Replace("\t", fill + "\t");
        }

        // The cell's paragraphs in reading order, with the cells of a nested table in its place.
        private static IEnumerable<WordParagraphInfo> CellParagraphs(WordTableCellInfo cell) => cell.Content.SelectMany(block =>
            block is WordTableInfo table ? table.Rows.SelectMany(row => row.Cells).SelectMany(CellParagraphs)
            : block is WordParagraphInfo paragraph ? new[] { paragraph } : Enumerable.Empty<WordParagraphInfo>());

        private static GoogleDocsFootnote ConvertNote(long? referenceId, IReadOnlyList<WordParagraphInfo> paragraphs) {
            var converted = new GoogleDocsFootnote {
                ReferenceId = referenceId,
            };

            foreach (var paragraph in paragraphs) {
                converted.AddParagraph(ConvertParagraph(paragraph));
            }

            return converted;
        }

        private static GoogleDocsTableCellBorder? ConvertBorder(WordTableCellBorderInfo? border) {
            if (border == null) {
                return null;
            }

            return new GoogleDocsTableCellBorder {
                Style = border.Style?.ToString(),
                ColorHex = border.Color?.ToRgbHex(),
                Size = border.Size.HasValue ? checked((uint)Math.Round(border.Size.Value.ToPoints() * 8D, MidpointRounding.AwayFromZero)) : null,
            };
        }

        private static GoogleDocsParagraphBorder? ConvertParagraphBorder(WordParagraphBorderInfo? border) {
            if (border == null) {
                return null;
            }

            return new GoogleDocsParagraphBorder {
                Style = border.Style?.ToString(),
                ColorHex = border.Color?.ToRgbHex(),
                Size = border.Size.HasValue ? checked((uint)Math.Round(border.Size.Value.ToPoints() * 8D, MidpointRounding.AwayFromZero)) : null,
                Space = border.Space.HasValue ? checked((uint)Math.Round(border.Space.Value.ToPoints(), MidpointRounding.AwayFromZero)) : null,
            };
        }

        private static bool HasSectionLayout(WordSectionInfo section) {
            return section.PageWidth.HasValue
                || section.PageHeight.HasValue
                || section.MarginTop.HasValue
                || section.MarginBottom.HasValue
                || section.MarginLeft.HasValue
                || section.MarginRight.HasValue
                || section.HeaderMargin.HasValue
                || section.FooterMargin.HasValue
                || (section.ColumnCount.HasValue && section.ColumnCount.Value > 1)
                || section.ColumnSpacing.HasValue
                || section.HasColumnSeparator
                || section.DifferentFirstPage
                || section.PageNumberStart.HasValue
                || string.Equals(section.Orientation, "Landscape", StringComparison.OrdinalIgnoreCase);
        }

        private static GoogleDocsSectionStyle? ConvertSectionStyle(WordSectionInfo section) {
            if (!HasSectionLayout(section)) {
                return null;
            }

            return new GoogleDocsSectionStyle {
                Orientation = section.Orientation,
                PageWidthPoints = section.PageWidth?.ToPoints(),
                PageHeightPoints = section.PageHeight?.ToPoints(),
                MarginTopPoints = section.MarginTop?.ToPoints(),
                MarginBottomPoints = section.MarginBottom?.ToPoints(),
                MarginLeftPoints = section.MarginLeft?.ToPoints(),
                MarginRightPoints = section.MarginRight?.ToPoints(),
                HeaderMarginPoints = section.HeaderMargin?.ToPoints(),
                FooterMarginPoints = section.FooterMargin?.ToPoints(),
                ColumnCount = section.ColumnCount,
                ColumnSpacingPoints = section.ColumnSpacing?.ToPoints(),
                HasColumnSeparator = section.HasColumnSeparator,
                UseFirstPageHeaderFooter = section.DifferentFirstPage,
                PageNumberStart = section.PageNumberStart,
            };
        }

        private static GoogleDocsTable ConvertTable(WordTableInfo table) {
            var converted = new GoogleDocsTable {
                RowCount = table.RowCount,
                ColumnCount = table.GridColumnCount,
                StyleName = table.StyleName,
                Title = table.Title,
                Description = table.Description,
                RepeatHeaderRow = table.RepeatHeaderRow,
                HasHorizontalMerges = table.HasHorizontalMerges,
                HasVerticalMerges = table.HasVerticalMerges,
            };

            foreach (var width in table.ColumnWidths) {
                converted.AddColumnWidth(width.ToPoints());
            }

            foreach (var row in table.Rows) {
                var convertedRow = new GoogleDocsTableRow {
                    RowIndex = row.RowIndex,
                };

                foreach (var cell in row.Cells) {
                    var convertedCell = new GoogleDocsTableCell {
                        ColumnIndex = (int)cell.LogicalColumnIndex,
                        ColumnSpan = Math.Max(1, cell.ColumnSpan),
                        RowSpan = Math.Max(1, cell.RowSpan),
                        ShadingFillColorHex = cell.FillColor?.ToRgbHex(),
                        LeftBorder = ConvertBorder(cell.LeftBorder),
                        RightBorder = ConvertBorder(cell.RightBorder),
                        TopBorder = ConvertBorder(cell.TopBorder),
                        BottomBorder = ConvertBorder(cell.BottomBorder),
                        HasHorizontalMerge = cell.HasHorizontalMerge,
                        HasVerticalMerge = cell.HasVerticalMerge,
                    };

                    foreach (var paragraph in CellParagraphs(cell)) {
                        convertedCell.AddParagraph(ConvertParagraph(paragraph));
                    }

                    convertedRow.AddCell(convertedCell);
                }

                converted.AddRow(convertedRow);
            }

            return converted;
        }
    }
}
