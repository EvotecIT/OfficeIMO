using OfficeIMO.Reader.FormatInternals;
using OfficeIMO.Word;
using System.Globalization;

namespace OfficeIMO.Reader.Word;

internal static class WordRichMapping {
    internal static OfficeDocumentReadResult Apply(
        WordDocumentInfo snapshot,
        IReadOnlyList<WordDocumentVisualInfo> pageSnapshots,
        ReaderOptions readerOptions,
        ReaderWordOptions options,
        OfficeDocumentReadResult result) {
        result.Source.Title = snapshot.Title;
        result.Source.Author = snapshot.Author;
        result.Source.Subject = snapshot.Subject;
        result.Source.Keywords = snapshot.Keywords;

        var blocks = new List<OfficeDocumentBlock>(snapshot.Sections.Sum(static section => section.Elements.Count));
        var tables = new List<ReaderTable>();
        var links = new List<OfficeDocumentLink>();
        var visuals = new List<ReaderVisual>(result.Visuals);
        var diagnostics = new List<OfficeDocumentDiagnostic>();
        var bodyHeadings = new WordHeadingHierarchy();
        int sourceBlockIndex = 0;
        int tableIndex = 0;
        int linkIndex = 0;
        for (int sectionIndex = 0; sectionIndex < snapshot.Sections.Count; sectionIndex++) {
            WordSectionInfo section = snapshot.Sections[sectionIndex];
            ProjectWordElements(
                section.Elements,
                result.Source.Path,
                "section-" + (sectionIndex + 1).ToString("D4", CultureInfo.InvariantCulture),
                readerOptions,
                bodyHeadings,
                blocks,
                tables,
                links,
                visuals,
                diagnostics,
                ref sourceBlockIndex,
                ref tableIndex,
                ref linkIndex);

            foreach (WordHeaderFooterInfo? headerFooter in new[] {
                section.DefaultHeader, section.FirstHeader, section.EvenHeader,
                section.DefaultFooter, section.FirstFooter, section.EvenFooter
            }) {
                if (headerFooter == null) continue;
                string owner = "section-" + (sectionIndex + 1).ToString("D4", CultureInfo.InvariantCulture)
                    + "-" + headerFooter.Kind + "-" + headerFooter.Variant;
                ProjectWordElements(headerFooter.Elements, result.Source.Path, owner, readerOptions, new WordHeadingHierarchy(),
                    blocks, tables, links, visuals, diagnostics, ref sourceBlockIndex, ref tableIndex, ref linkIndex);
            }
        }

        if (options.IncludeFootnotes) {
            ProjectWordNotes(snapshot, result.Source.Path, readerOptions, blocks, links, visuals, diagnostics, ref sourceBlockIndex, ref linkIndex);
        }
        if (diagnostics.Count > 0) result.Diagnostics = result.Diagnostics.Concat(diagnostics).ToArray();

        var metadata = new[] {
            BuildCountMetadataEntry("word-section-count", "word.structure", "SectionCount", snapshot.Sections.Count)
        };
        IReadOnlyList<OfficeDocumentPage> pages = BuildWordPages(pageSnapshots, result.Source.Path);
        // Rendered lines carry page identity, not source paragraph/table identity. Use the
        // same instances for searching and page output without guessing source associations.
        IReadOnlyList<OfficeDocumentBlock> projectedBlocks = options.IncludePageLocations && readerOptions.Projection == ReaderProjection.Full
            ? pages.SelectMany(static page => page.Blocks).ToArray()
            : blocks;
        IReadOnlyList<string> capabilities = options.IncludePageLocations && readerOptions.Projection == ReaderProjection.Full
            ? new[] {
                "officeimo.word.inspection-snapshot",
                "officeimo.reader.word.rich-v5",
                "officeimo.reader.word.pages.computed"
            }
            : new[] {
                "officeimo.word.inspection-snapshot",
                "officeimo.reader.word.rich-v5"
            };
        return DocumentReaderEngine.EnrichDocumentResult(
            result,
            capabilities,
            projectedBlocks,
            tables,
            links,
            visuals,
            pages,
            metadata);
    }

    private static IReadOnlyList<OfficeDocumentPage> BuildWordPages(
        IReadOnlyList<WordDocumentVisualInfo> pageSnapshots,
        string? sourcePath) {
        if (pageSnapshots.Count == 0) {
            return Array.Empty<OfficeDocumentPage>();
        }

        var pages = new List<OfficeDocumentPage>(pageSnapshots.Count);
        foreach (WordDocumentVisualInfo snapshot in pageSnapshots) {
            int pageNumber = snapshot.PageIndex + 1;
            var pageBlocks = new List<OfficeDocumentBlock>();
            // Reuse the PDF text compositor so formatting boundaries cannot split
            // a searchable word or phrase into unrelated Reader blocks.
            var lines = OfficeIMO.Pdf.TextLayoutEngine.BuildLines(
                snapshot.TextSpans.Where(span => span.IsVisible).ToArray(),
                new OfficeIMO.Pdf.TextLayoutEngine.Options { SplitWideSameBaselineRuns = true });
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                var line = lines[lineIndex];
                if (string.IsNullOrWhiteSpace(line.Text)) continue;
                string blockId = "word-page-" + pageNumber.ToString("D4", CultureInfo.InvariantCulture) +
                    "-line-" + lineIndex.ToString("D4", CultureInfo.InvariantCulture);
                pageBlocks.Add(new OfficeDocumentBlock {
                    Id = blockId,
                    Kind = "text-line",
                    Text = line.Text,
                    Location = new ReaderLocation {
                        Path = sourcePath,
                        PageNumber = pageNumber,
                        SourceBlockKind = "text-line",
                        BlockAnchor = blockId
                    },
                    Region = new OfficeDocumentRegion {
                        X = line.XStart,
                        Y = line.Y,
                        Width = line.XEnd - line.XStart,
                        Height = 0D
                    }
                });
            }

            pages.Add(new OfficeDocumentPage {
                Number = pageNumber,
                Name = "Page " + pageNumber.ToString(CultureInfo.InvariantCulture),
                Width = snapshot.Width,
                Height = snapshot.Height,
                Location = new ReaderLocation {
                    Path = sourcePath,
                    PageNumber = pageNumber,
                    SourceBlockKind = "page",
                    BlockAnchor = "word-page-" + pageNumber.ToString("D4", CultureInfo.InvariantCulture)
                },
                Blocks = pageBlocks.AsReadOnly()
            });
        }

        return pages.AsReadOnly();
    }

    private static void ProjectWordNotes(
        WordDocumentInfo snapshot,
        string? sourcePath,
        ReaderOptions options,
        List<OfficeDocumentBlock> blocks,
        List<OfficeDocumentLink> links,
        List<ReaderVisual> visuals,
        List<OfficeDocumentDiagnostic> diagnostics,
        ref int sourceBlockIndex,
        ref int linkIndex) {
        var emitted = new HashSet<string>(StringComparer.Ordinal);
        int noteIndex = 0;
        foreach (WordSectionInfo section in snapshot.Sections) {
            foreach (WordParagraphInfo paragraph in EnumerateWordParagraphs(section)) {
                foreach (WordRunInfo run in paragraph.RunsWithFieldResults) {
                    if (run.Footnote != null) {
                        ProjectWordNote("footnote", run.Footnote.ReferenceId, run.Footnote.Paragraphs, sourcePath, options, blocks, links, visuals, diagnostics, emitted, ref sourceBlockIndex, ref noteIndex, ref linkIndex);
                    }
                    if (run.Endnote != null) {
                        ProjectWordNote("endnote", run.Endnote.ReferenceId, run.Endnote.Paragraphs, sourcePath, options, blocks, links, visuals, diagnostics, emitted, ref sourceBlockIndex, ref noteIndex, ref linkIndex);
                    }
                }
            }
        }
    }

    private static IEnumerable<WordParagraphInfo> EnumerateWordParagraphs(WordSectionInfo section) {
        foreach (WordParagraphInfo paragraph in EnumerateWordParagraphs(section.Elements)) yield return paragraph;
        foreach (WordHeaderFooterInfo? headerFooter in new[] {
            section.DefaultHeader, section.FirstHeader, section.EvenHeader,
            section.DefaultFooter, section.FirstFooter, section.EvenFooter
        }) {
            if (headerFooter == null) continue;
            foreach (WordParagraphInfo paragraph in EnumerateWordParagraphs(headerFooter.Elements)) yield return paragraph;
        }
    }

    internal static IEnumerable<WordParagraphInfo> EnumerateWordParagraphs(IEnumerable<WordBlockInfo> elements) {
        foreach (WordBlockInfo element in elements) {
            if (element is WordParagraphInfo paragraph) {
                yield return paragraph;
            } else if (element is WordTableInfo table) {
                foreach (WordTableRowInfo row in table.Rows) {
                    foreach (WordTableCellInfo cell in row.Cells) {
                        foreach (WordParagraphInfo cellParagraph in EnumerateWordParagraphs(cell.Content)) yield return cellParagraph;
                    }
                }
            }
        }
    }

    private static void ProjectWordNote(
        string kind,
        long? referenceId,
        IReadOnlyList<WordParagraphInfo> noteParagraphs,
        string? sourcePath,
        ReaderOptions options,
        List<OfficeDocumentBlock> blocks,
        List<OfficeDocumentLink> links,
        List<ReaderVisual> visuals,
        List<OfficeDocumentDiagnostic> diagnostics,
        HashSet<string> emitted,
        ref int sourceBlockIndex,
        ref int noteIndex,
        ref int linkIndex) {
        string text = string.Join(
            Environment.NewLine,
            noteParagraphs.Select(static paragraph => paragraph.Text).Where(static value => !string.IsNullOrWhiteSpace(value)));
        string identity = referenceId.HasValue
            ? kind + ":" + referenceId.Value.ToString(CultureInfo.InvariantCulture)
            : kind + ":ordinal:" + noteIndex.ToString(CultureInfo.InvariantCulture);
        if (!emitted.Add(identity)) return;
        if (string.IsNullOrWhiteSpace(text)) {
            // A note can hold nothing but a chart that cannot be read.
            var emptyLocation = new ReaderLocation { Path = sourcePath, SourceBlockKind = kind };
            foreach (WordParagraphInfo paragraph in noteParagraphs) AddWordParagraphCharts(paragraph, emptyLocation, options, visuals, diagnostics);
            return;
        }

        string reference = referenceId.HasValue
            ? referenceId.Value.ToString(CultureInfo.InvariantCulture).Replace("-", "negative-")
            : noteIndex.ToString("D4", CultureInfo.InvariantCulture);
        string anchor = "word-" + kind + "-" + reference;
        var location = new ReaderLocation {
            Path = sourcePath,
            SourceBlockIndex = sourceBlockIndex,
            SourceBlockKind = kind,
            BlockAnchor = anchor
        };
        blocks.Add(new OfficeDocumentBlock {
            Id = anchor,
            Kind = kind,
            Text = text,
            Location = location
        });
        foreach (WordParagraphInfo paragraph in noteParagraphs) {
            AddWordParagraphLinks(paragraph, location, links, ref linkIndex);
            AddWordParagraphCharts(paragraph, location, options, visuals, diagnostics);
        }
        sourceBlockIndex++;
        noteIndex++;
    }

    private static void ProjectWordElements(
        IReadOnlyList<WordBlockInfo> elements,
        string? sourcePath,
        string owner,
        ReaderOptions options,
        WordHeadingHierarchy headings,
        List<OfficeDocumentBlock> blocks,
        List<ReaderTable> tables,
        List<OfficeDocumentLink> links,
        List<ReaderVisual> visuals,
        List<OfficeDocumentDiagnostic> diagnostics,
        ref int sourceBlockIndex,
        ref int tableIndex,
        ref int linkIndex) {
        string anchorPrefix = "word-" + owner + "-block-";
        for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
            WordBlockInfo element = elements[elementIndex];
            string anchor = DocumentReaderEngine.BuildNumberedId(anchorPrefix, elementIndex);
            ReaderLocation location = new ReaderLocation {
                Path = sourcePath,
                SourceBlockIndex = sourceBlockIndex,
                SourceBlockKind = element.Kind,
                BlockAnchor = anchor
            };

            if (element is WordParagraphInfo paragraph) {
                int? headingLevel = paragraph.AuthoredHeadingLevel;
                if (headingLevel is int level) headings.Enter(level, paragraph.Text);
                location.HeadingPath = headings.Path;
                string kind = headingLevel.HasValue ? "heading" : paragraph.IsListItem ? "list-item" : "paragraph";
                location.SourceBlockKind = kind;
                blocks.Add(new OfficeDocumentBlock {
                    Id = anchor,
                    Kind = kind,
                    Text = paragraph.Text,
                    Level = headingLevel ?? paragraph.ListLevel,
                    Marker = paragraph.ListMarker,
                    ListIndex = paragraph.ListIndex,
                    Location = location
                });
                AddWordParagraphLinks(paragraph, location, links, ref linkIndex);
                AddWordParagraphCharts(paragraph, location, options, visuals, diagnostics);
            } else if (element is WordTableInfo table) {
                location.HeadingPath = headings.Path;
                ReaderLocation tableLocation = CloneWordLocation(location, "table", anchor);
                tableLocation.TableIndex = tableIndex;
                ReaderTable mapped = WordTableProjection.Map(table, tableLocation, tableIndex++, options.MaxTableRows);
                if (WordTableProjection.DescribeFlattenedStructure(table, tableLocation) is { } diagnostic) diagnostics.Add(diagnostic);
                blocks.Add(new OfficeDocumentBlock {
                    Id = anchor,
                    Kind = "table",
                    Text = DocumentReaderEngine.BuildRichTableText(mapped),
                    Location = location
                });
                tables.Add(mapped);
                foreach (WordTableRowInfo row in table.Rows) {
                    foreach (WordTableCellInfo cell in row.Cells) {
                        foreach (WordParagraphInfo cellParagraph in EnumerateWordParagraphs(cell.Content)) {
                            AddWordParagraphLinks(cellParagraph, location, links, ref linkIndex);
                            AddWordParagraphCharts(cellParagraph, location, options, visuals, diagnostics);
                        }
                    }
                }
            } else if (element is WordEmbeddedDocumentInfo embedded && embedded.Text.Length > 0) {
                location.HeadingPath = headings.Path;
                blocks.Add(new OfficeDocumentBlock { Id = anchor, Kind = element.Kind, Text = embedded.Text, Location = location });
            }
            sourceBlockIndex++;
        }
    }

    private static void AddWordParagraphLinks(
        WordParagraphInfo paragraph,
        ReaderLocation ownerLocation,
        List<OfficeDocumentLink> links,
        ref int linkIndex) {
        int runIndex = -1;
        foreach (WordRunInfo run in paragraph.RunsWithFieldResults) {
            runIndex++;
            if (!run.IsHyperlink || (string.IsNullOrWhiteSpace(run.HyperlinkUri) && string.IsNullOrWhiteSpace(run.HyperlinkAnchor))) continue;
            links.Add(new OfficeDocumentLink {
                Id = "word-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                Kind = string.IsNullOrWhiteSpace(run.HyperlinkUri) ? "internal" : "uri",
                Uri = run.HyperlinkUri,
                DestinationName = run.HyperlinkAnchor,
                Text = run.Text,
                Location = CloneWordLocation(ownerLocation, "hyperlink", ownerLocation.BlockAnchor + "-link-" + runIndex.ToString("D4", CultureInfo.InvariantCulture))
            });
            linkIndex++;
        }
    }

    // The words of a chart are in the paragraph's text; its values are only in the visual.
    private static void AddWordParagraphCharts(WordParagraphInfo paragraph, ReaderLocation ownerLocation, ReaderOptions options,
        List<ReaderVisual> visuals, List<OfficeDocumentDiagnostic> diagnostics) {
        foreach (WordGraphicText graphic in paragraph.Graphics) {
            if (graphic.Chart == null && graphic.Nodes.Count == 0) {
                if (graphic.Kind == "chart") {
                    diagnostics.Add(DocumentReaderEngine.BuildWarningDiagnostic("A chart was not read, because its part is missing or damaged.", ownerLocation));
                }
                continue;
            }
            if (options.Projection != ReaderProjection.Full || graphic.Source is not { } chart) continue;
            if (!chart.TryGetOfficeSnapshot(null, null, out OfficeChartSnapshot snapshot, out string? reason, out _, dataOnly: true)) {
                diagnostics.Add(DocumentReaderEngine.BuildWarningDiagnostic("The values of a chart were not read. " + reason, ownerLocation));
                continue;
            }
            visuals.Add(ReaderChartVisual.Create("officeimo-word-chart", snapshot, graphic.Chart!.AxisTitles,
                CloneWordLocation(ownerLocation, "chart", ownerLocation.BlockAnchor)));
        }
    }

    private static ReaderLocation CloneWordLocation(ReaderLocation source, string kind, string? anchor) {
        return new ReaderLocation {
            Path = source.Path,
            SourceBlockIndex = source.SourceBlockIndex,
            HeadingPath = source.HeadingPath,
            SourceBlockKind = kind,
            BlockAnchor = anchor
        };
    }

    private static OfficeDocumentMetadataEntry BuildCountMetadataEntry(string id, string category, string name, int count) {
        return new OfficeDocumentMetadataEntry {
            Id = id,
            Category = category,
            Name = name,
            Value = count.ToString(CultureInfo.InvariantCulture),
            ValueType = "count"
        };
    }
}
