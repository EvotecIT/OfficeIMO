using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Merges the specified A1 range.
        /// </summary>
        internal void MergeRange(string a1Range) {
            ExcelA1.ParseRange(a1Range);
            WriteLock(() => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode worksheet = WorksheetGridRoot;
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
            });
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
            OfficeXmlNode merges = WorksheetGridRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "mergeCells");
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
                var inline = new InlineString();
                bool hasLineBreak = false;
                foreach (var run in runs) {
                    var text = new Text(Utilities.ExcelSanitizer.EncodeXString(run.Text ?? string.Empty)) { Space = SpaceProcessingModeValues.Preserve };
                    hasLineBreak |= text.Text.IndexOf('\n') >= 0 || text.Text.IndexOf('\r') >= 0;
                    var properties = new RunProperties();
                    if (run.BoldSpecified) properties.Append(new Bold { Val = run.Bold });
                    if (run.ItalicSpecified) properties.Append(new Italic { Val = run.Italic });
                    if (run.UnderlineStyle.HasValue) {
                        properties.Append(new Underline { Val = run.UnderlineStyle.Value.ToOpenXml() });
                    } else if (run.UnderlineSpecified) {
                        properties.Append(new Underline { Val = run.Underline ? UnderlineValues.Single : UnderlineValues.None });
                    }
                    if (run.StrikethroughSpecified) properties.Append(new Strike { Val = run.Strikethrough });
                    if (run.Color.HasValue) properties.Append(ExcelColor.ToSpreadsheetColor(run.Color.Value, _excelDocument.ColorTheme));
                    if (!string.IsNullOrWhiteSpace(run.FontFamily)) properties.Append(new RunFont { Val = run.FontFamily });
                    if (run.FontSize.HasValue) properties.Append(new FontSize { Val = run.FontSize.Value.ToPoints() });
                    ExcelRichTextRun.AppendFontMetadata(properties, run);

                    var openXmlRun = new Run();
                    if (properties.HasChildren) {
                        openXmlRun.Append(properties);
                    }
                    openXmlRun.Append(text);
                    inline.Append(openXmlRun);
                }

                PrepareTableHeaderRichText(row, column, OfficeXmlNode.FromSdk(inline));
                var cell = GetCell(row, column);
                ClearCellValueMetadata(cell);
                cell.CellFormula = null;
                cell.CellValue = null;
                cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString;
                cell.InlineString = inline;
                if (hasLineBreak) ApplyWrapText(cell);
                _excelDocument.MarkFormulaInputMutation();
                ClearHeaderCache();
            });
        }

        /// <summary>Installs imported rich text runs on a cell, keeping its style and other cell metadata.</summary>
        internal void SetImportedRichText(int row, int column, InlineString inline) {
            ArgumentNullException.ThrowIfNull(inline);
            WriteLock(() => {
                var cell = GetCell(row, column);
                cell.CellFormula = null;
                cell.CellValue = null;
                cell.DataType = DocumentFormat.OpenXml.Spreadsheet.CellValues.InlineString;
                cell.InlineString = inline;
            });
        }

        /// <summary>
        /// Reads rich text runs from an inline-string or shared-string cell.
        /// </summary>
        internal IReadOnlyList<ExcelRichTextRun> GetRichText(int row, int column) {
            var cell = TryGetExistingCell(row, column);
            IEnumerable<Run>? openXmlRuns = cell?.InlineString?.Elements<Run>();
            if (openXmlRuns == null
                && cell?.DataType?.Value == DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString
                && int.TryParse(cell.CellValue?.InnerText, NumberStyles.None, CultureInfo.InvariantCulture, out int sharedStringIndex)
                && sharedStringIndex >= 0) {
                SharedStringItem? sharedStringItem = _spreadSheetDocument.WorkbookPart?
                    .SharedStringTablePart?
                    .SharedStringTable?
                    .Elements<SharedStringItem>()
                    .ElementAtOrDefault(sharedStringIndex);
                openXmlRuns = sharedStringItem?.Elements<Run>();
            }

            if (openXmlRuns == null) {
                return Array.Empty<ExcelRichTextRun>();
            }

            var runs = new List<ExcelRichTextRun>();
            foreach (var run in openXmlRuns) {
                var properties = run.RunProperties;
                var text = Utilities.ExcelSanitizer.DecodeXString(run.Text?.Text ?? string.Empty);
                runs.Add(ExcelRichTextRun.FromOpenXml(text, properties));
            }

            return runs;
        }
    }
}
