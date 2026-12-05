using System.Collections;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using OfficeIMO.Data;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int MaximumObjectTableColumns = 1_024;
        private const long MaximumObjectTableCells = 100_000L;
        /// <summary>
        ///     Adds a table with the specified rows, columns and physical bounds.
        ///     Omitted geometry uses the canonical content frame below the title.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointTable AddTable(int rows, int columns, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null) {
            bool automatic = !left.HasValue && !top.HasValue && !width.HasValue && !height.HasValue;
            PowerPointLayoutBox defaults = left.HasValue && top.HasValue && width.HasValue && height.HasValue
                ? new PowerPointLayoutBox(left.Value, top.Value, width.Value, height.Value) : GetAuthoringContentBounds(automatic);
            long nativeLeft = (left ?? defaults.Left).ToEmus();
            long nativeTop = (top ?? defaults.Top).ToEmus();
            long nativeWidth = (width ?? defaults.Width).ToEmus();
            long nativeHeight = (height ?? defaults.Height).ToEmus();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(rows);

            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columns);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeWidth, nameof(width));
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nativeHeight, nameof(height));
            PowerPointTable table = CreateTable(rows, columns, nativeLeft, nativeTop, nativeWidth, nativeHeight);
            if (automatic) AttachAuthoringContent(table);
            return table;
        }

        private PowerPointTable CreateTable(int rows, int columns, long left, long top, long width, long height) {
            uint id = AllocateShapeId();
            string name = GenerateUniqueName("Table");
            PowerPointPartRef part = PartRef;
            const int p = OfficeXmlNamespaces.PresentationML;
            const int a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode tree = new PSlideView(part.Root).GetOrAddCSld().GetOrAddSpTree().Element;
            OfficeXmlNode frame = tree.CreateElement(p, "graphicFrame");
            OfficeXmlNode nonVisual = frame.AppendNew(p, "nvGraphicFramePr");
            OfficeXmlNode drawing = nonVisual.AppendNew(p, "cNvPr");
            drawing.SetUInt32Attribute("id", id);
            drawing.SetAttribute("name", name);
            nonVisual.AppendNew(p, "cNvGraphicFramePr");
            nonVisual.AppendNew(p, "nvPr");

            OfficeXmlNode transform = frame.AppendNew(p, "xfrm");
            OfficeXmlNode offset = transform.AppendNew(a, "off");
            offset.SetInt64Attribute("x", left);
            offset.SetInt64Attribute("y", top);
            OfficeXmlNode extents = transform.AppendNew(a, "ext");
            extents.SetInt64Attribute("cx", width);
            extents.SetInt64Attribute("cy", height);

            OfficeXmlNode graphic = frame.AppendNew(a, "graphic").AppendNew(a, "graphicData");
            graphic.SetAttribute("uri", "http://schemas.openxmlformats.org/drawingml/2006/table");
            OfficeXmlNode table = graphic.AppendNew(a, "tbl");
            OfficeXmlNode properties = table.AppendNew(a, "tblPr");
            properties.SetBooleanAttribute("firstRow", true);
            properties.SetBooleanAttribute("bandRow", true);
            properties.AppendNew(a, "tableStyleId").SetInnerText("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");

            OfficeXmlNode grid = table.AppendNew(a, "tblGrid");
            long columnWidth = (long)Math.Round(width * (1D / columns));
            for (int column = 0; column < columns; column++) {
                OfficeXmlNode gridColumn = grid.AppendNew(a, "gridCol");
                long allocated = column == columns - 1 ? width - (columnWidth * (columns - 1)) : columnWidth;
                gridColumn.SetInt64Attribute("w", allocated);
                AppendTableExtension(gridColumn, "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}", "colId", 20000U + (uint)column);
            }
            long rowHeight = (long)Math.Floor(height / (double)rows);
            for (int row = 0; row < rows; row++) {
                OfficeXmlNode tableRow = table.AppendNew(a, "tr");
                tableRow.SetInt64Attribute("h", row == rows - 1 ? height - rowHeight * (rows - 1) : rowHeight);
                for (int column = 0; column < columns; column++) {
                    OfficeXmlNode cell = tableRow.AppendNew(a, "tc");
                    OfficeXmlNode body = cell.AppendNew(a, "txBody");
                    body.AppendNew(a, "bodyPr");
                    body.AppendNew(a, "lstStyle");
                    OfficeXmlNode paragraph = body.AppendNew(a, "p");
                    OfficeXmlNode run = paragraph.AppendNew(a, "r");
                    run.AppendNew(a, "rPr").SetAttribute("lang", PowerPointTableTextDefaults.Language);
                    run.AppendNew(a, "t");
                    paragraph.AppendNew(a, "endParaRPr").SetAttribute("lang", PowerPointTableTextDefaults.Language);
                    cell.AppendNew(a, "tcPr");
                }
                AppendTableExtension(tableRow, "{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}", "rowId", 10000U + (uint)row);
            }
            frame = tree.InsertBefore(frame, FindTerminalPresentationExtension(tree));
            part.MarkEdited();
            return TrackShape((PowerPointTable)WrapSlideShape(frame, part)!);
        }

        private static void AppendTableExtension(OfficeXmlNode parent, string uri, string name, uint value) {
            const int a = OfficeXmlNamespaces.DrawingML;
            const string metadataNamespace = "http://schemas.microsoft.com/office/drawing/2014/main";
            OfficeXmlNode extension = parent.AppendNew(a, "extLst").AppendNew(a, "ext");
            extension.SetAttribute("uri", uri);
            OfficeXmlNode metadata = extension.Append(extension.CreateElement(metadataNamespace, name, "a16"));
            metadata.DeclareNamespace("a16", metadataNamespace);
            metadata.SetUInt32Attribute("val", value);
        }

        /// <summary>
        ///     Adds a table with a style preset applied.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointTable AddTable(int rows, int columns, PowerPointTableStylePreset preset, OfficeLength? left = null,
            OfficeLength? top = null, OfficeLength? width = null, OfficeLength? height = null) {
            PowerPointTable table = AddTable(rows, columns, left, top, width, height);
            table.ApplyStyle(preset);
            return table;
        }

        /// <summary>
        ///     Adds a table with a table style name applied.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointTable AddTable(int rows, int columns, string styleName, OfficeLength? left = null, OfficeLength? top = null,
            OfficeLength? width = null, OfficeLength? height = null, bool ignoreCase = true, bool? firstRow = null,
            bool? lastRow = null, bool? firstColumn = null, bool? lastColumn = null, bool? bandedRows = null,
            bool? bandedColumns = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(styleName);

            PowerPointTable table = AddTable(rows, columns, left, top, width, height);
            table.ApplyStyleByName(styleName, ignoreCase, firstRow, lastRow, firstColumn, lastColumn, bandedRows,
                bandedColumns);
            return table;
        }

        /// <summary>
        ///     Adds a table using a layout box.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointTable AddTable(int rows, int columns, PowerPointLayoutBox layout) {
            return AddTable(rows, columns, layout.Left, layout.Top, layout.Width, layout.Height);
        }

        /// <summary>
        ///     Adds a table built from a sequence of objects.
        /// </summary>
        public PowerPointTable AddTable<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)] T>(IEnumerable<T> data, Action<ObjectFlattenerOptions>? configure,
            bool includeHeaders = true, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(data);

            var options = new ObjectFlattenerOptions();
            configure?.Invoke(options);
            Func<int, string?> maxColumnsGuidance = GetObjectTableColumnLimitGuidance;
            Func<long, string?> maxCellsGuidance = GetObjectTableCellLimitGuidance;
            options.MaxColumns = Math.Min(options.MaxColumns, MaximumObjectTableColumns);
            options.MaxCells = Math.Min(options.MaxCells, MaximumObjectTableCells);
            var flattener = new ObjectFlattener();

            ObjectTableProjection projection = flattener.FlattenRows(
                data,
                options,
                "PowerPoint AddTable",
                includeHeaders ? 1 : 0,
                columnLimitGuidance: maxColumnsGuidance,
                cellLimitGuidance: maxCellsGuidance);
            IReadOnlyList<string> paths = projection.Columns;

            if (paths.Count == 0) {
                throw new InvalidOperationException("No columns could be resolved from the supplied data.");
            }

            var headers = paths.Select(p => TransformHeader(p, options)).ToList();
            var rowsData = new List<object?[]>();

            foreach (Dictionary<string, object?> dict in projection.Rows) {
                if (options.CollectionMode == CollectionMode.ExpandRows) {
                    var collectionPath = paths.FirstOrDefault(p =>
                        dict.TryGetValue(p, out var val) && val is IEnumerable && val is not string);
                    if (collectionPath != null && dict[collectionPath] is IEnumerable coll) {
                        bool expanded = false;
                        int collectionItems = 0;
                        foreach (object? element in coll) {
                            if (collectionItems >= options.MaxCollectionItems) {
                                throw new InvalidDataException(
                                    $"PowerPoint AddTable nested collection exceeds the {options.MaxCollectionItems}-item flattening limit.");
                            }
                            if (rowsData.Count >= options.MaxRows) {
                                throw new InvalidDataException(
                                    $"PowerPoint AddTable nested expansion exceeds the {options.MaxRows}-row materialization limit.");
                            }
                            EnsureObjectTableCellLimit(
                                rowsData.Count + 1,
                                paths.Count,
                                includeHeaders,
                                options.MaxCells,
                                maxCellsGuidance);
                            expanded = true;
                            var rowValues = paths.Select(p => p == collectionPath ? element :
                                dict.TryGetValue(p, out var v) ? v :
                                (options.DefaultValues.TryGetValue(p, out var d) ? d : null)).ToArray();
                            rowsData.Add(rowValues);
                            collectionItems++;
                        }
                        if (!expanded) {
                            if (rowsData.Count >= options.MaxRows) {
                                throw new InvalidDataException(
                                    $"PowerPoint AddTable exceeds the {options.MaxRows}-row materialization limit.");
                            }
                            EnsureObjectTableCellLimit(
                                rowsData.Count + 1,
                                paths.Count,
                                includeHeaders,
                                options.MaxCells,
                                maxCellsGuidance);
                            rowsData.Add(paths.Select(p => dict.TryGetValue(p, out var v) ? v :
                                (options.DefaultValues.TryGetValue(p, out var d) ? d : null)).ToArray());
                        }
                        continue;
                    }
                }

                if (rowsData.Count >= options.MaxRows) {
                    throw new InvalidDataException(
                        $"PowerPoint AddTable exceeds the {options.MaxRows}-row materialization limit.");
                }
                EnsureObjectTableCellLimit(
                    rowsData.Count + 1,
                    paths.Count,
                    includeHeaders,
                    options.MaxCells,
                    maxCellsGuidance);
                rowsData.Add(paths.Select(p => dict.TryGetValue(p, out var v) ? v :
                    (options.DefaultValues.TryGetValue(p, out var d) ? d : null)).ToArray());
            }

            int totalRows = rowsData.Count + (includeHeaders ? 1 : 0);
            if (totalRows <= 0) {
                throw new InvalidOperationException("No data rows were generated.");
            }

            PowerPointTable table = AddTable(totalRows, headers.Count, left, top, width, height);
            table.HeaderRow = includeHeaders;
            table.BandedRows = true;

            int rowIndex = 0;
            if (includeHeaders) {
                for (int c = 0; c < headers.Count; c++) {
                    table.GetCell(0, c).Text = headers[c];
                }
                rowIndex = 1;
            }

            foreach (object?[] row in rowsData) {
                for (int c = 0; c < headers.Count; c++) {
                    string value = OfficeIMO.OfficeRoundTripNumberText.FormatObject(row[c], CultureInfo.InvariantCulture) ?? string.Empty;
                    table.GetCell(rowIndex, c).Text = value;
                }
                rowIndex++;
            }

            var columns = headers
                .Select(header => PowerPointTableColumn<object?[]>.Create(header, _ => null))
                .ToList();
            ApplyColumnWidths(table, (width ?? OfficeLength.Emus(5000000L)).ToEmus(), columns);
            return table;
        }

        private static void EnsureObjectTableCellLimit(
            int dataRowCount,
            int columnCount,
            bool includeHeaders,
            long maximumCells,
            Func<long, string?>? limitGuidance = null) {
            long projectedCells = ((long)dataRowCount + (includeHeaders ? 1L : 0L)) * columnCount;
            if (projectedCells > maximumCells) {
                string guidance = limitGuidance?.Invoke(projectedCells)
                    ?? $"If this materialization is intentional, raise the limit with configure: options => options.MaxCells = {projectedCells}.";
                throw new InvalidDataException(
                    $"PowerPoint AddTable requires at least {projectedCells} cells, exceeding the {maximumCells}-cell materialization limit (MaxCells). {guidance}");
            }
        }

        /// <summary>
        ///     Adds a table using explicit column bindings.
        /// </summary>
        public PowerPointTable AddTable<T>(IEnumerable<T> data, IEnumerable<PowerPointTableColumn<T>> columns,
            bool includeHeaders = true, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(data);
            ArgumentNullException.ThrowIfNull(columns);

            var columnList = MaterializeObjectTableItemsBounded(
                columns,
                MaximumObjectTableColumns,
                $"PowerPoint AddTable exceeds the {MaximumObjectTableColumns}-column materialization limit.");
            if (columnList.Count == 0) {
                throw new ArgumentException("At least one column is required.", nameof(columns));
            }

            int maximumDataRows = checked((int)Math.Max(
                0L,
                MaximumObjectTableCells / columnList.Count - (includeHeaders ? 1L : 0L)));
            var items = MaterializeObjectTableItemsBounded(
                data,
                maximumDataRows,
                $"PowerPoint AddTable exceeds the {MaximumObjectTableCells}-cell materialization limit.");
            EnsureObjectTableCellLimit(
                items.Count,
                columnList.Count,
                includeHeaders,
                MaximumObjectTableCells,
                GetObjectTableCellLimitGuidance);

            int totalRows = items.Count + (includeHeaders ? 1 : 0);
            if (totalRows == 0) {
                throw new InvalidOperationException("No data rows were generated.");
            }

            PowerPointTable table = AddTable(totalRows, columnList.Count, left, top, width, height);
            table.HeaderRow = includeHeaders;
            table.BandedRows = true;

            int rowIndex = 0;
            if (includeHeaders) {
                for (int c = 0; c < columnList.Count; c++) {
                    table.GetCell(0, c).Text = columnList[c].Header;
                }
                rowIndex = 1;
            }

            foreach (var item in items) {
                for (int c = 0; c < columnList.Count; c++) {
                    object? value = columnList[c].ValueSelector(item);
                    string text = OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, CultureInfo.InvariantCulture) ?? string.Empty;
                    table.GetCell(rowIndex, c).Text = text;
                }
                rowIndex++;
            }

            ApplyColumnWidths(table, table.Width.ToEmus(), columnList);
            return table;
        }

        private static string? GetObjectTableColumnLimitGuidance(int requiredColumns) =>
            requiredColumns > MaximumObjectTableColumns
                ? $"Select fewer columns or split the data across multiple tables; PowerPoint AddTable's {MaximumObjectTableColumns}-column limit cannot be overridden."
                : null;

        private static string? GetObjectTableCellLimitGuidance(long requiredCells) =>
            requiredCells > MaximumObjectTableCells
                ? $"Select fewer rows or columns, or split the data across multiple tables; PowerPoint AddTable's {MaximumObjectTableCells}-cell limit cannot be overridden."
                : null;

        private static List<TItem> MaterializeObjectTableItemsBounded<TItem>(
            IEnumerable<TItem> source,
            int maximumItems,
            string limitMessage) {
            int capacity = source is IReadOnlyCollection<TItem> readOnlyCollection
                ? readOnlyCollection.Count
                : source is ICollection<TItem> collection
                    ? collection.Count
                    : 0;
            if (capacity > maximumItems) throw new InvalidDataException(limitMessage);

            var items = capacity > 0 ? new List<TItem>(capacity) : new List<TItem>();
            foreach (TItem item in source) {
                if (items.Count >= maximumItems) throw new InvalidDataException(limitMessage);
                items.Add(item);
            }
            return items;
        }

        /// <summary>
        ///     Adds a table using explicit column bindings with a style preset applied.
        /// </summary>
        public PowerPointTable AddTable<T>(IEnumerable<T> data, IEnumerable<PowerPointTableColumn<T>> columns,
            PowerPointTableStylePreset preset, bool includeHeaders = true, OfficeLength? left = null, OfficeLength? top = null,
            OfficeLength? width = null, OfficeLength? height = null) {
            PowerPointTable table = AddTable(data, columns, includeHeaders, left, top, width, height);
            table.ApplyStyle(preset);
            return table;
        }

        /// <summary>
        ///     Adds a table using explicit column bindings with a table style name applied.
        /// </summary>
        public PowerPointTable AddTable<T>(IEnumerable<T> data, IEnumerable<PowerPointTableColumn<T>> columns,
            string styleName, bool includeHeaders = true, OfficeLength? left = null, OfficeLength? top = null, OfficeLength? width = null,
            OfficeLength? height = null, bool ignoreCase = true, bool? firstRow = null, bool? lastRow = null,
            bool? firstColumn = null, bool? lastColumn = null, bool? bandedRows = null, bool? bandedColumns = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(styleName);

            PowerPointTable table = AddTable(data, columns, includeHeaders, left, top, width, height);
            table.ApplyStyleByName(styleName, ignoreCase, firstRow, lastRow, firstColumn, lastColumn, bandedRows,
                bandedColumns);
            return table;
        }

        /// <summary>
        ///     Adds a table using explicit column bindings and a layout box.
        /// </summary>
        public PowerPointTable AddTable<T>(IEnumerable<T> data, IEnumerable<PowerPointTableColumn<T>> columns,
            PowerPointLayoutBox layout, bool includeHeaders = true) {
            return AddTable(data, columns, includeHeaders, layout.Left, layout.Top, layout.Width, layout.Height);
        }

        private static void ApplyColumnWidths<T>(PowerPointTable table, long tableWidthEmus,
            IReadOnlyList<PowerPointTableColumn<T>> columns) {
            bool hasExplicitWidths = columns.Any(c => c.Width.HasValue);
            if (!hasExplicitWidths) {
                table.SetColumnWidthsEvenly();
                return;
            }

            long totalWidth = tableWidthEmus > 0 ? tableWidthEmus : table.Width.ToEmus();
            if (totalWidth <= 0) {
                table.SetColumnWidthsEvenly();
                return;
            }

            long used = columns.Sum(c => c.Width?.ToEmus() ?? 0L);
            if (used > totalWidth) {
                throw new ArgumentException(
                    $"Explicit column widths ({used}) exceed table width ({totalWidth}).",
                    nameof(columns));
            }
            int remainingCount = columns.Count(c => !c.Width.HasValue);
            long remaining = Math.Max(0L, totalWidth - used);
            long fallbackWidth = remainingCount > 0 ? remaining / remainingCount : 0L;

            for (int i = 0; i < columns.Count; i++) {
                long width = columns[i].Width?.ToEmus() ?? fallbackWidth;
                table.SetColumnWidth(i,global::OfficeIMO.OfficeLength.Emus(width));
            }

            long assigned = columns.Sum(c => c.Width?.ToEmus() ?? fallbackWidth);
            long delta = totalWidth - assigned;
            if (delta != 0 && columns.Count > 0) {
                int adjustIndex = columns.Count - 1;
                long current = (table.GetColumnWidth(adjustIndex)).ToEmus();
                long updated = current + delta;
                if (updated <= 0) {
                    throw new InvalidOperationException("Computed table column width is not positive.");
                }
                table.SetColumnWidth(adjustIndex,global::OfficeIMO.OfficeLength.Emus(updated));
            }
        }



        private static string TransformHeader(string path, ObjectFlattenerOptions opts) {
            if (opts.TableOptions is { } tableOptions && (tableOptions.HeaderRenames.ContainsKey(path) || tableOptions.HeaderTransform != null))
                return OfficeIMO.Core.Internal.ObjectDataHelpers.GetTableHeader(path, tableOptions);
            path = opts.GetHeaderPath(path);
            return opts.HeaderCase switch {
                HeaderCase.Pascal => string.Concat(path.Split('.').Select(s => char.ToUpperInvariant(s[0]) + s.Substring(1))),
                HeaderCase.Title => string.Join(" ", path.Split('.').Select(s => CultureInfo.CurrentCulture.TextInfo.ToTitleCase(s.ToLowerInvariant()))),
                _ => path
            };
        }

    }
}
