using OfficeIMO.Excel.OpenXml;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Merges the specified A1 range.
        /// </summary>
        internal void MergeRange(string a1Range) {
            ExcelA1.ParseRange(a1Range);
            // Merging is often done once per row of a large sheet, so the lock takes static state rather than closures.
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), (Sheet: this, Range: a1Range), static state => {
                state.Sheet.MergeRangeLocked(state.Range);
                state.Sheet.MarkRequiresSavePreparation();
            });
        }

        private void MergeRangeLocked(string a1Range) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode merges = worksheet.Child(spreadsheet, "mergeCells");
            if (merges.IsNone) {
                OfficeXmlNode reference = worksheet.Child(spreadsheet, "customSheetViews");
                if (reference.IsNone) {
                    OfficeXmlNode terminal = worksheet.LastChild;
                    if (terminal.Is(spreadsheet, "extLst")) reference = terminal;
                }
                merges = worksheet.InsertBefore(worksheet.CreateElement(spreadsheet, "mergeCells"), reference);
            }

            MergeReferenceIndex index = MergeIndexFor(merges);
            bool? contains = index.Contains(merges, a1Range, out uint mergeCount);
            if (contains == null) {
                // A remembered merge is no longer what the worksheet holds, so answer from the worksheet itself.
                index = new MergeReferenceIndex(merges);
                Persistence.MergeReferences = index;
                contains = index.Contains(merges, a1Range, out mergeCount);
            }
            if (contains == true) {
                return;
            }

            OfficeXmlNode merge = merges.CreateElement(spreadsheet, "mergeCell");
            merge.SetAttribute("ref", a1Range);
            OfficeXmlNode last = merges.LastChild;
            merge = merges.InsertBefore(merge, last.Is(spreadsheet, "extLst") ? last : default);
            merges.SetUInt32Attribute("count", mergeCount + 1U);
            index.Appended(merge, a1Range);
        }

        private MergeReferenceIndex MergeIndexFor(OfficeXmlNode merges) {
            if (Persistence.MergeReferences is not { } index || !index.Serves(merges)) {
                index = new MergeReferenceIndex(merges);
                Persistence.MergeReferences = index;
            }
            return index;
        }

        /// <summary>
        /// Drops the merge index after merge cells are removed or their references rewritten in place. The index
        /// belongs to the worksheet part, so every wrapper of the same part sees the invalidation.
        /// </summary>
        private void InvalidateMergeReferenceIndex() => Persistence.MergeReferences = null;

        /// <summary>
        /// Remembers the merge references of one merge list so merging many ranges does not
        /// rescan every earlier merge. It serves only the element it indexed while that element's last child is the
        /// last merge it saw, so a reloaded worksheet or a merge appended elsewhere rebuilds it; removals and in-place
        /// reference rewrites invalidate it explicitly. A remembered match is confirmed against the live element.
        /// </summary>
        private sealed class MergeReferenceIndex {
            private readonly OfficeXmlNode _merges;
            private readonly Dictionary<string, OfficeXmlNode> _references = new(StringComparer.OrdinalIgnoreCase);
            private OfficeXmlNode _lastChild;
            private uint _count;

            internal MergeReferenceIndex(OfficeXmlNode merges) {
                _merges = merges;
                foreach (OfficeXmlNode merge in merges.Children(OfficeXmlNamespaces.SpreadsheetML, "mergeCell")) {
                    _count++;
                    if (merge.Attribute("ref") is string reference && !_references.ContainsKey(reference)) _references.Add(reference, merge);
                }
                _lastChild = merges.LastChild;
            }

            internal bool Serves(OfficeXmlNode merges) => merges.Equals(_merges) && merges.LastChild.Equals(_lastChild);

            /// <summary>True when the range is merged, false when it is not, or null when a remembered merge no longer
            /// holds that reference and the index must be rebuilt.</summary>
            internal bool? Contains(OfficeXmlNode merges, string reference, out uint count) {
                count = _count;
                if (!_references.TryGetValue(reference, out OfficeXmlNode merge)) return false;
                return merge.Parent.Equals(merges)
                    && string.Equals(merge.Attribute("ref"), reference, StringComparison.OrdinalIgnoreCase)
                    ? true
                    : null;
            }

            internal void Appended(OfficeXmlNode merge, string reference) {
                _count++;
                if (!_references.ContainsKey(reference)) _references.Add(reference, merge);
                _lastChild = _merges.LastChild;
            }
        }

        /// <summary>
        /// Removes merge definitions that overlap the supplied A1 range.
        /// </summary>
        internal void UnmergeRange(string a1Range) {
            var bounds = ExcelA1.ParseRange(a1Range);
            WriteLock(() => UnmergeRangeCore(bounds));
        }

        private void UnmergeRangeCore((int r1, int c1, int r2, int c2) bounds) {
            OfficeXmlNode merges = WorksheetMetadataRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "mergeCells");
            if (merges.IsNone) return;
            if (!MergeCellsOverlap(merges, bounds)) return;
            InvalidateMergeReferenceIndex();

            bool changed = false;
            uint remainingCount = 0;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode merge = merges.Child(spreadsheet, "mergeCell");
            while (merge.Exists) {
                OfficeXmlNode next = merge.NextSiblingNamed(spreadsheet, "mergeCell");
                if (merge.Attribute("ref") is string reference
                    && TryParseReference(reference, out var mergeBounds)
                    && RangesOverlapInclusive(bounds, mergeBounds)) {
                    merge.Remove();
                    changed = true;
                } else {
                    remainingCount++;
                }
                merge = next;
            }

            if (changed) merges.SetUInt32Attribute("count", remainingCount);
        }

        private static bool MergeCellsOverlap(OfficeXmlNode merges, (int r1, int c1, int r2, int c2) bounds) {
            foreach (OfficeXmlNode merge in merges.Children(OfficeXmlNamespaces.SpreadsheetML, "mergeCell")) {
                if (merge.Attribute("ref") is string reference
                    && TryParseReference(reference, out var mergeBounds)
                    && RangesOverlapInclusive(bounds, mergeBounds)) {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Writes rich inline text runs into a cell.
        /// </summary>
        internal void SetRichText(int row, int column, IEnumerable<ExcelRichTextRun> runs) {
            ArgumentNullException.ThrowIfNull(runs);
            if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                MaterializeDeferredDataSetImportIfNeeded();
            }
            WriteLock(() => {
                EnsureDynamicArrayCellWritable(row, column);
                OfficeXmlNode inline = ExcelGridMarkup.CreateInlineString();
                bool hasLineBreak = false;
                foreach (ExcelRichTextRun run in runs) {
                    string text = run.Text ?? string.Empty;
                    hasLineBreak |= text.IndexOf('\n') >= 0 || text.IndexOf('\r') >= 0;
                    AppendRichInlineRun(inline, text, run);
                }

                PrepareTableHeaderRichText(row, column, inline);
                var cell = GetCell(row, column);
                ClearCellValueMetadata(cell);
                cell.CellFormula = null;
                cell.ValueText = null;
                cell.ValueType = ExcelCellValueType.InlineString;
                cell.InlineString = inline;
                if (hasLineBreak) ApplyWrapText(cell);
                _excelDocument.MarkFormulaInputMutation();
                ClearHeaderCache();
            });
        }

        /// <summary>Installs imported rich text runs on a cell, keeping its style and other cell metadata.</summary>
        internal void SetImportedRichText(int row, int column, OfficeXmlNode inline) {
            WriteLock(() => {
                var cell = GetCell(row, column);
                cell.CellFormula = null;
                cell.ValueText = null;
                cell.ValueType = ExcelCellValueType.InlineString;
                cell.InlineString = inline;
            });
        }

        /// <summary>
        /// Reads rich text runs from an inline-string or shared-string cell.
        /// </summary>
        internal IReadOnlyList<ExcelRichTextRun> GetRichText(int row, int column, bool includeSharedStrings = true) =>
            GetRichText(row, column, includeSharedStrings, null, 0, out _);

        private IReadOnlyList<ExcelRichTextRun> GetRichText(int row, int column, bool includeSharedStrings,
            Dictionary<(int Index, int Font), IReadOnlyList<ExcelRichTextRun>>? cache, int font, out int sharedIndex) {
            sharedIndex = -1;
            using Locking.ReadScope read = EnterCellReadLock();
            // A compact cell is read where it is, so a read leaves the row as compact and fast to search as it was.
            ExcelGridCell? cell = ProbeCell(row, column, out ExcelGridRow? storedRow, out ExcelStoredCell stored);
            string? sharedStringText;
            if (storedRow != null) {
                if (stored.Type != ExcelStoredCellType.SharedString) return Array.Empty<ExcelRichTextRun>();
                sharedStringText = stored.Value;
            } else {
                if (cell == null) return Array.Empty<ExcelRichTextRun>();
                if (cell.InlineString.Exists) return ReadInlineRichText(cell.InlineString, ExcelPartRef.Workbook(_excelDocument), decode: true);
                if (cell.ValueType != ExcelCellValueType.SharedString) return Array.Empty<ExcelRichTextRun>();
                sharedStringText = cell.ValueText;
            }

            if (!includeSharedStrings || !int.TryParse(sharedStringText, NumberStyles.None, CultureInfo.InvariantCulture, out int sharedStringIndex)) {
                return Array.Empty<ExcelRichTextRun>();
            }

            if (cache != null && cache.TryGetValue((sharedStringIndex, font), out var cached)) {
                sharedIndex = -2;
                return cached;
            }
            sharedIndex = sharedStringIndex;
            OfficeXmlNode table = ExcelPartRef.Workbook(_excelDocument).WorkbookSharedStrings.Root;
            OfficeXmlNode item = _excelDocument.SharedStringItemAt(table, sharedStringIndex);
            if (item.Exists) return ReadInlineRichText(item, ExcelPartRef.Workbook(_excelDocument), decode: true);
            return Array.Empty<ExcelRichTextRun>();
        }

        /// <summary>
        /// Reads the runs of a cell as an export shows them inside a cell with <paramref name="cellStyle"/>: colors are
        /// resolved to literals, and what a run doesn't specify is taken from the cell.
        /// </summary>
        internal IReadOnlyList<ExcelRichTextRun> GetDisplayRichText(int row, int column, ExcelCellStyleInfo cellStyle, bool includeSharedStrings = true,
            Dictionary<(int Index, int Font), IReadOnlyList<ExcelRichTextRun>>? cache = null) {
            // Only the six resets in ApplyOverCellFont affect a run. Reuse it even across unrelated cell styles.
            int font = (cellStyle.Bold ? 1 : 0) | (cellStyle.Italic ? 2 : 0) | (cellStyle.Underline ? 4 : 0)
                | (cellStyle.Strikethrough ? 8 : 0) | (cellStyle.Baseline is not (null or OfficeTextBaseline.Normal) ? 16 : 0)
                | (ExcelColor.TryFromArgb(cellStyle.FontColorArgb) is OfficeColor colorValue && colorValue != OfficeColor.Black ? 32 : 0);
            IReadOnlyList<ExcelRichTextRun> runs = GetRichText(row, column, includeSharedStrings, cache, font, out int index);
            if (index == -2) return runs;
            if (cache != null && index >= 0) cache[(index, font)] = runs;
            ExcelRichTextRun? previous = null;
            foreach (ExcelRichTextRun run in runs) {
                // A run of an .xls file may start inside a CR LF pair, which is one line break and stays in one run.
                if (previous != null && previous.Text.EndsWith("\r", StringComparison.Ordinal) && run.Text.StartsWith("\n", StringComparison.Ordinal)) {
                    previous.Text += "\n";
                    run.Text = run.Text.Substring(1);
                }
                previous = run;
                run.ApplyOverCellFont(cellStyle);
                if (run.Color is { IsThemeRole: true } color) run.Color = _excelDocument.ResolveThemeRole(color);
            }
            return runs;
        }

        internal static IReadOnlyList<ExcelRichTextRun> ReadInlineRichText(OfficeXmlNode inline, ExcelPartRef? workbook, bool decode) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var runs = new List<ExcelRichTextRun>();
            foreach (OfficeXmlNode run in inline.Children(spreadsheet, "r")) {
                string text = run.Child(spreadsheet, "t").InnerText;
                if (decode) text = Utilities.ExcelSanitizer.DecodeXString(text);
                runs.Add(ExcelRichTextRun.FromMarkup(text, run.Child(spreadsheet, "rPr"), workbook));
            }
            return runs;
        }

        private void AppendRichInlineRun(OfficeXmlNode inline, string text, ExcelRichTextRun run, bool encodeText = true) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode node = inline.Append(inline.CreateElement(spreadsheet, "r"));
            OfficeXmlNode properties = node.CreateElement(spreadsheet, "rPr");
            OfficeXmlNode Add(string name) => properties.Append(properties.CreateElement(spreadsheet, name));
            void Value(string name, string? value) => Add(name).SetAttribute("val", value);
            void Flag(string name, bool value) => Add(name).SetBooleanAttribute("val", value);

            if (run.BoldSpecified) Flag("b", run.Bold);
            if (run.ItalicSpecified) Flag("i", run.Italic);
            if (run.UnderlineStyle is OfficeTextDecorationStyle underline) Value("u", underline.ToOpenXmlToken());
            else if (run.UnderlineSpecified) Value("u", run.Underline ? "single" : "none");
            if (run.StrikethroughSpecified) Flag("strike", run.Strikethrough);
            if (run.Color is OfficeColor color) {
                OfficeXmlNode colorNode = Add("color");
                uint? theme = OfficeOpenXmlThemeColorResolver.GetSpreadsheetThemeColorIndex(color.ThemeSlot);
                if (theme.HasValue) colorNode.SetUInt32Attribute("theme", theme);
                else colorNode.SetAttribute("rgb", color.Resolve(_excelDocument.EffectiveCreationTheme).ToArgbHex());
            }
            if (!string.IsNullOrWhiteSpace(run.FontFamily)) Value("rFont", run.FontFamily);
            if (run.FontSize is OfficeLength size) Add("sz").SetDoubleAttribute("val", size.ToPoints());
            if (run.Baseline is OfficeTextBaseline alignment) Value("vertAlign", alignment.ToOpenXmlToken());
            if (run.Outline) Add("outline");
            if (run.Shadow) Add("shadow");
            if (run.Condense) Add("condense");
            if (run.Extend) Add("extend");
            if (run.FontFamilyClassification is byte family) Add("family").SetUInt32Attribute("val", family);
            if (run.FontCharacterSet is byte characterSet) Add("charset").SetUInt32Attribute("val", characterSet);
            if (properties.FirstChild.Exists) node.Append(properties);
            if (encodeText) {
                ExcelGridMarkup.AppendInlineText(node, text);
            } else {
                OfficeXmlNode value = node.Append(node.CreateElement(spreadsheet, "t"));
                value.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                value.SetInnerText(text);
            }
        }
    }
}
