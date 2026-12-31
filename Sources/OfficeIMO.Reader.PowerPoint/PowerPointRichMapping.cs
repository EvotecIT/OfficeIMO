using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using System.Globalization;
using System.Text;
using System.Text.Json;

namespace OfficeIMO.Reader.PowerPoint;

internal static partial class PowerPointRichMapping {
    internal static OfficeDocumentReadResult Apply(
        PowerPointDocument presentation,
        ReaderOptions readerOptions,
        ReaderPowerPointOptions options,
        OfficeDocumentReadResult result,
        CancellationToken cancellationToken) {
        OfficeDocumentProperties properties = presentation.Properties;
        result.Source.Title = properties.Title;
        result.Source.Author = properties.Author;
        result.Source.Subject = properties.Subject;
        result.Source.Keywords = properties.Keywords;

        var blocks = new List<OfficeDocumentBlock>();
        var tables = new List<ReaderTable>();
        var links = new List<OfficeDocumentLink>();
        var visuals = new List<ReaderVisual>();
        var pages = new List<OfficeDocumentPage>(presentation.Slides.Count);
        int tableIndex = 0;
        int linkIndex = 0;
        int shapeCount = 0;
        int chartCount = 0;
        for (int slideIndex = 0; slideIndex < presentation.Slides.Count; slideIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PowerPointSlide slide = presentation.Slides[slideIndex];
            if (!options.IncludeHiddenSlides && slide.Hidden) continue;
            int slideNumber = slideIndex + 1;
            var slideBlocks = new List<OfficeDocumentBlock>();
            var slideTables = new List<ReaderTable>();
            var slideLinks = new List<OfficeDocumentLink>();
            PowerPointShape[] slideShapes = slide.EnumerateShownShapes(options.IncludeHiddenShapes, drawnCharts: false).ToArray();
            for (int shapeIndex = 0; shapeIndex < slideShapes.Length; shapeIndex++) {
                PowerPointShape shape = slideShapes[shapeIndex];
                shapeCount++;
                string shapeAnchor = "powerpoint-slide-" + slideNumber.ToString("D4", CultureInfo.InvariantCulture)
                    + "-shape-" + (shape.Id?.ToString(CultureInfo.InvariantCulture) ?? shapeIndex.ToString(CultureInfo.InvariantCulture));
                ReaderLocation location = BuildPowerPointLocation(result.Source.Path, slideNumber, shapeIndex, ResolvePowerPointShapeKind(shape), shapeAnchor);
                OfficeDocumentRegion? region = BuildPowerPointRegion(shape, out bool? isAxisAligned);

                if (shape is PowerPointTextBox textBox) {
                    ProjectPowerPointTextBox(textBox, location, region, slideBlocks, slideLinks, ref linkIndex);
                } else if (shape is PowerPointTable table) {
                    ReaderTable mapped = MapPowerPointTable(slide, table, location, tableIndex++, readerOptions.MaxTableRows);
                    tables.Add(mapped);
                    slideTables.Add(mapped);
                    slideBlocks.Add(new OfficeDocumentBlock {
                        Id = shapeAnchor,
                        Kind = "table",
                        Text = DocumentReaderEngine.BuildRichTableText(mapped),
                        Location = location,
                        Region = region
                    });
                    AddPowerPointTableLinks(table, location, region, slideLinks, ref linkIndex);
                } else if (shape is PowerPointChart chart) {
                    chartCount++;
                    PowerPointGraphicText? chartWords = PowerPointGraphicText.Read(shape);
                    string chartText = shape.Name ?? "Chart";
                    if (readerOptions.Projection == ReaderProjection.Full && chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot)) {
                        chartText = snapshot.Title ?? snapshot.Name;
                        string payload = BuildPowerPointChartPayload(snapshot, chartWords?.AxisTitles);
                        visuals.Add(new ReaderVisual {
                            Kind = "chart",
                            Language = "officeimo-powerpoint-chart",
                            Content = payload,
                            PayloadHash = OfficeDocumentAssetHash.ComputeSha256Hex(Encoding.UTF8.GetBytes(payload)),
                            SourceName = snapshot.Name,
                            Width = snapshot.Width.ToPoints(),
                            Height = snapshot.Height.ToPoints(),
                            X = region?.X,
                            Y = region?.Y,
                            PlacedWidth = region?.Width,
                            PlacedHeight = region?.Height,
                            PlacementCount = 1,
                            HasGeometry = region != null,
                            IsAxisAligned = isAxisAligned,
                            Location = BuildPowerPointLocation(result.Source.Path, slideNumber, shapeIndex, "chart", shapeAnchor)
                        });
                    }
                    slideBlocks.Add(new OfficeDocumentBlock { Id = shapeAnchor, Kind = "chart", Text = GraphicText(chartWords) ?? chartText, Location = location, Region = region });
                } else {
                    slideBlocks.Add(new OfficeDocumentBlock {
                        Id = shapeAnchor,
                        Kind = ResolvePowerPointShapeKind(shape),
                        Text = GraphicText(PowerPointGraphicText.Read(shape))
                            ?? shape.AltText ?? shape.Name ?? shape.ShapeContentType.ToString(),
                        Location = location,
                        Region = region
                    });
                }

                if (shape.Hyperlink != null) {
                    slideLinks.Add(BuildPowerPointLink(
                        "powerpoint-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                        shape.Hyperlink.ToString(),
                        shape.AltText ?? shape.Name,
                        location,
                        region));
                    linkIndex++;
                }
            }

            if (options.IncludeSpeakerNotes && slide.Notes.TryGetExistingText(out string notesText)) {
                string notesAnchor = "powerpoint-slide-" + slideNumber.ToString("D4", CultureInfo.InvariantCulture) + "-notes";
                slideBlocks.Add(new OfficeDocumentBlock {
                    Id = notesAnchor,
                    Kind = "speaker-notes",
                    Text = notesText,
                    Location = BuildPowerPointLocation(result.Source.Path, slideNumber, null, "speaker-notes", notesAnchor)
                });
            }

            blocks.AddRange(slideBlocks);
            links.AddRange(slideLinks);
            pages.Add(new OfficeDocumentPage {
                Number = slideNumber,
                Name = ResolvePowerPointSlideName(slideShapes, slideNumber),
                Width = presentation.SlideSize.Width.ToPoints(),
                Height = presentation.SlideSize.Height.ToPoints(),
                Location = BuildPowerPointLocation(result.Source.Path, slideNumber, null, "slide", "powerpoint-slide-" + slideNumber.ToString("D4", CultureInfo.InvariantCulture)),
                Blocks = slideBlocks,
                Tables = slideTables,
                Assets = result.Assets.Where(asset => asset.Location.Slide == slideNumber).ToArray(),
                Links = slideLinks,
                Forms = Array.Empty<OfficeDocumentFormField>()
            });
        }

        var metadata = new[] {
            DocumentReaderEngine.BuildCountMetadataEntry("powerpoint-shape-count", "powerpoint.structure", "ShapeCount", shapeCount),
            DocumentReaderEngine.BuildCountMetadataEntry("powerpoint-chart-count", "powerpoint.structure", "ChartCount", readerOptions.Projection == ReaderProjection.Full ? visuals.Count : chartCount)
        };
        return DocumentReaderEngine.EnrichDocumentResult(
            result,
            readerOptions.Projection == ReaderProjection.Full
                ? new[] { "officeimo.powerpoint.shape-model", "officeimo.powerpoint.chart-snapshot", "officeimo.reader.powerpoint.rich-v5" }
                : new[] { "officeimo.powerpoint.shape-model", "officeimo.reader.powerpoint.rich-v5" },
            blocks,
            tables,
            links,
            visuals,
            pages,
            metadata);
    }

    private static void ProjectPowerPointTextBox(
        PowerPointTextBox textBox,
        ReaderLocation shapeLocation,
        OfficeDocumentRegion? region,
        List<OfficeDocumentBlock> blocks,
        List<OfficeDocumentLink> links,
        ref int linkIndex) {
        IReadOnlyList<PowerPointParagraphContent> paragraphs = PowerPointSlideContentProjection.ProjectParagraphs(textBox);
        bool isTitle = textBox.ShapePlaceholderType == PowerPointPlaceholderType.Title || textBox.ShapePlaceholderType == PowerPointPlaceholderType.CenteredTitle;
        ProjectPowerPointParagraphs(paragraphs, isTitle, shapeLocation, region, blocks, links, ref linkIndex);
    }

    // Projects text-box paragraphs as heading, list-item and paragraph blocks; links are optional.
    private static void ProjectPowerPointParagraphs(
        IReadOnlyList<PowerPointParagraphContent> paragraphs,
        bool isTitle,
        ReaderLocation shapeLocation,
        OfficeDocumentRegion? region,
        List<OfficeDocumentBlock> blocks,
        List<OfficeDocumentLink>? links,
        ref int linkIndex) {
        if (paragraphs.Count == 0) {
            blocks.Add(new OfficeDocumentBlock { Id = shapeLocation.BlockAnchor!, Kind = "text-box", Text = string.Empty, Location = shapeLocation, Region = region });
            return;
        }

        var numberingState = new Dictionary<int, (int Number, int? StartAt, PowerPointNumberingScheme? Scheme)>();
        // A text body holds its own lists; a paragraph that is not a list item ends the list before it.
        var lists = new ReaderListIdentitySequence(shapeLocation.BlockAnchor + "-");
        for (int paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++) {
            PowerPointParagraphContent paragraph = paragraphs[paragraphIndex];
            bool isList = paragraph.BulletCharacter != null || paragraph.IsNumbered;
            int level = paragraph.Level ?? 0;
            string? marker = paragraph.BulletCharacter;
            if (isTitle) {
                marker = null;
                numberingState.Clear();
            } else if (!isList) {
                numberingState.Clear();
            } else if (paragraph.IsNumbered) {
                foreach (int nestedLevel in numberingState.Keys
                             .Where(candidate => candidate > level)
                             .ToArray()) {
                    numberingState.Remove(nestedLevel);
                }
                int number = PowerPointParagraphNumberingState.Next(numberingState, level, paragraph.NumberingStartAt, paragraph.NumberingScheme);
                marker = PowerPointNumberingFormatter.FormatMarker(number,
                    paragraph.NumberingScheme);
            } else {
                foreach (int resetLevel in numberingState.Keys
                             .Where(candidate => candidate >= level)
                             .ToArray()) {
                    numberingState.Remove(resetLevel);
                }
            }
            string kind = isTitle ? "heading" : isList ? "list-item" : "paragraph";
            string? listId = null;
            if (isTitle || !isList) lists.Break();
            else listId = lists.Next(level);
            ReaderLocation location = BuildPowerPointLocation(
                shapeLocation.Path,
                shapeLocation.Slide!.Value,
                shapeLocation.SourceBlockIndex,
                kind,
                shapeLocation.BlockAnchor + "-paragraph-" + paragraphIndex.ToString("D4", CultureInfo.InvariantCulture));
            blocks.Add(new OfficeDocumentBlock {
                Id = location.BlockAnchor!,
                Kind = kind,
                Text = paragraph.Text,
                Level = isTitle ? 1 : paragraph.Level,
                Marker = marker,
                ListId = listId,
                Location = location,
                Region = region
            });
            if (links != null) AddPowerPointInlineLinks(paragraph.Inlines, location, region, links, ref linkIndex);
        }
    }

    private static void AddPowerPointInlineLinks(
        IReadOnlyList<PowerPointInlineContent> inlines,
        ReaderLocation location,
        OfficeDocumentRegion? region,
        List<OfficeDocumentLink> links,
        ref int linkIndex) {
        int runIndex = -1;
        foreach (PowerPointInlineContent inline in inlines) {
            if (inline.Kind != PowerPointParagraphInlineKind.Run) continue;
            runIndex++;
            if (inline.Hyperlink == null) continue;
            links.Add(BuildPowerPointLink(
                "powerpoint-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                inline.Hyperlink.ToString(),
                inline.Text,
                BuildPowerPointLocation(location.Path, location.Slide!.Value, location.SourceBlockIndex, "hyperlink", location.BlockAnchor + "-link-" + runIndex.ToString("D4", CultureInfo.InvariantCulture)),
                region));
            linkIndex++;
        }
    }

    private static void AddPowerPointTableLinks(
        PowerPointTable table,
        ReaderLocation location,
        OfficeDocumentRegion? region,
        List<OfficeDocumentLink> links,
        ref int linkIndex) {
        foreach (PowerPointTableRow row in table.Rows) {
            foreach (PowerPointTableCell cell in row.Cells) {
                foreach (PowerPointParagraph paragraph in cell.Paragraphs) {
                    AddPowerPointRunLinks(paragraph.Runs, location, region, links, ref linkIndex);
                }
            }
        }
    }

    private static void AddPowerPointRunLinks(
        IReadOnlyList<PowerPointTextRun> runs,
        ReaderLocation location,
        OfficeDocumentRegion? region,
        List<OfficeDocumentLink> links,
        ref int linkIndex) {
        for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
            PowerPointTextRun run = runs[runIndex];
            if (run.Hyperlink == null) continue;
            links.Add(BuildPowerPointLink(
                "powerpoint-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                run.Hyperlink.ToString(),
                run.Text,
                BuildPowerPointLocation(location.Path, location.Slide!.Value, location.SourceBlockIndex, "hyperlink", location.BlockAnchor + "-link-" + runIndex.ToString("D4", CultureInfo.InvariantCulture)),
                region));
            linkIndex++;
        }
    }

    private static OfficeDocumentLink BuildPowerPointLink(string id, string uri, string? text, ReaderLocation location, OfficeDocumentRegion? region) {
        return new OfficeDocumentLink { Id = id, Kind = "uri", Uri = uri, Text = text, Location = location, Region = region };
    }

    // What a chart or SmartArt diagram says, one text per line; null when it has no words.
    private static string? GraphicText(PowerPointGraphicText? graphic) =>
        graphic != null && graphic.Lines.Any() ? string.Join(Environment.NewLine, graphic.Lines) : null;

    private static ReaderTable MapPowerPointTable(PowerPointSlide slide, PowerPointTable table, ReaderLocation location, int tableIndex, int maxRows) {
        IReadOnlyList<PowerPointTableRowContent> sourceRows = PowerPointSlideContentProjection.ProjectTable(table, slide.PartRef).Rows;
        IReadOnlyList<IReadOnlyList<string>> cellTexts = sourceRows
            .Select(row => (IReadOnlyList<string>)row.Cells.Select(static cell => cell.Text).ToArray())
            .ToArray();
        ReaderTable mapped = MapPowerPointTable(table.Name, table.ColumnCount, table.FirstRow, cellTexts, location, tableIndex, maxRows);
        mapped.MergedCells = ReaderTableMergedCells.Create(
            sourceRows.SelectMany(static (row, rowIndex) => row.Cells.Select((cell, column) => (rowIndex, column, cell.RowSpan, cell.ColumnSpan))),
            table.FirstRow && sourceRows.Count > 0 ? 1 : 0, mapped.Columns, mapped.Rows);
        return mapped;
    }

    private static ReaderTable MapPowerPointTable(string? name, int gridColumnCount, bool headerRow,
        IReadOnlyList<IReadOnlyList<string>> sourceRows, ReaderLocation location, int tableIndex, int maxRows) {
        int columnCount = Math.Max(gridColumnCount, sourceRows.Count == 0 ? 0 : sourceRows.Max(static row => row.Count));
        bool hasHeaderRow = headerRow && sourceRows.Count > 0;
        IReadOnlyList<string> columns = hasHeaderRow
            ? Enumerable.Range(0, columnCount).Select(index => GetPowerPointCellText(sourceRows[0], index, "Column " + (index + 1).ToString(CultureInfo.InvariantCulture))).ToArray()
            : DocumentReaderEngine.BuildFallbackColumns(columnCount);
        int dataStart = hasHeaderRow ? 1 : 0;
        int totalRows = Math.Max(0, sourceRows.Count - dataStart);
        int emittedRows = maxRows > 0 ? Math.Min(totalRows, maxRows) : totalRows;
        IReadOnlyList<IReadOnlyList<string>> rows = sourceRows.Skip(dataStart).Take(emittedRows)
            .Select(row => (IReadOnlyList<string>)Enumerable.Range(0, columnCount).Select(index => GetPowerPointCellText(row, index, string.Empty)).ToArray())
            .ToArray();
        ReaderLocation tableLocation = BuildPowerPointLocation(location.Path, location.Slide!.Value, location.SourceBlockIndex, "table", location.BlockAnchor ?? "powerpoint-table-" + tableIndex.ToString("D4", CultureInfo.InvariantCulture));
        tableLocation.TableIndex = tableIndex;
        return new ReaderTable {
            Title = name ?? "PowerPoint table " + (tableIndex + 1).ToString(CultureInfo.InvariantCulture),
            Kind = "powerpoint-table",
            Location = tableLocation,
            Columns = columns,
            GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, index => hasHeaderRow && GetPowerPointCellText(sourceRows[0], index, string.Empty).Length > 0),
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows),
            Rows = rows,
            TotalRowCount = totalRows,
            Truncated = emittedRows < totalRows
        };
    }

    private static string GetPowerPointCellText(IReadOnlyList<string> row, int index, string fallback) {
        if (index >= row.Count || string.IsNullOrWhiteSpace(row[index])) return fallback;
        return row[index];
    }

    private static string BuildPowerPointChartPayload(OfficeChartSnapshot snapshot, IReadOnlyList<string>? axisTitles) {
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream)) {
            writer.WriteStartObject();
            writer.WriteString("name", snapshot.Name);
            writer.WriteString("title", snapshot.Title);
            writer.WriteString("kind", OfficeIMO.Internal.OfficeChartTypeName.Format(snapshot.ChartType));
            if (axisTitles is { Count: > 0 }) {
                writer.WritePropertyName("axisTitles");
                writer.WriteStartArray();
                foreach (string axisTitle in axisTitles) writer.WriteStringValue(axisTitle);
                writer.WriteEndArray();
            }
            writer.WritePropertyName("categories");
            writer.WriteStartArray();
            foreach (string category in snapshot.Data.Categories) writer.WriteStringValue(category);
            writer.WriteEndArray();
            writer.WritePropertyName("series");
            writer.WriteStartArray();
            foreach (OfficeSeries series in snapshot.Data.Series) {
                writer.WriteStartObject();
                writer.WriteString("name", series.Name);
                WritePowerPointChartValues(writer, "values", series.Values);
                if (series.XValues == null) {
                    writer.WriteNull("xValues");
                } else {
                    WritePowerPointChartValues(writer, "xValues", series.XValues);
                }
                writer.WriteString("kind", series.ChartType.HasValue ? OfficeIMO.Internal.OfficeChartTypeName.Format(series.ChartType.Value) : null);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteEndObject();
        }
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void WritePowerPointChartValues(Utf8JsonWriter writer, string propertyName, IReadOnlyList<double> values) {
        writer.WritePropertyName(propertyName);
        writer.WriteStartArray();
        foreach (double value in values) ReaderJsonWriter.WriteNumberValue(writer, value);
        writer.WriteEndArray();
    }

    private static string ResolvePowerPointSlideName(IEnumerable<PowerPointShape> slideShapes, int slideNumber) {
        PowerPointTextBox? title = slideShapes.OfType<PowerPointTextBox>().FirstOrDefault(textBox =>
            textBox.ShapePlaceholderType == PowerPointPlaceholderType.Title || textBox.ShapePlaceholderType == PowerPointPlaceholderType.CenteredTitle);
        string? text = title?.Text?.Trim();
        return string.IsNullOrWhiteSpace(text) ? "Slide " + slideNumber.ToString(CultureInfo.InvariantCulture) : text!;
    }

    private static string ResolvePowerPointShapeKind(PowerPointShape shape) {
        return shape.ShapeContentType.ToString().ToLowerInvariant();
    }

    private static OfficeDocumentRegion? BuildPowerPointRegion(PowerPointShape shape, out bool? isAxisAligned) {
        isAxisAligned = null;
        if (!PowerPointGroupGeometry.TryGetSlideBounds(shape, out var bounds)) return null;
        isAxisAligned = bounds.IsAxisAligned;
        return new OfficeDocumentRegion { X = bounds.Left, Y = bounds.Top, Width = bounds.Width, Height = bounds.Height };
    }

    private static ReaderLocation BuildPowerPointLocation(string? path, int slide, int? sourceBlockIndex, string kind, string anchor) {
        return new ReaderLocation {
            Path = path,
            Slide = slide,
            SourceBlockIndex = sourceBlockIndex,
            SourceBlockKind = kind,
            BlockAnchor = anchor
        };
    }
}
