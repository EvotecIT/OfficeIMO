using System.Buffers;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Writes the owned grid into the worksheet's sheetData position without opening cell elements.</summary>
    internal static class ExcelWorksheetGridSerializer {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string RowDescentNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
        private static readonly string[] RowAttributes = {
            "r", "spans", "s", "customFormat", "ht", "hidden", "customHeight", "outlineLevel", "collapsed",
            "thickTop", "thickBot", "ph"
        };
        private static readonly string[] CellAttributes = { "r", "s", "t", "cm", "vm", "ph" };
        internal static readonly string[] FormulaAttributes = { "t", "aca", "ref", "dt2D", "dtr", "del1", "del2", "r1", "r2", "ca", "si", "bx" };

        internal static void Write(Stream destination, ExcelWorksheetGrid grid, byte[] shell, int length) {
            var reader = new OfficeXmlPullReader(shell, length, new OfficeXmlNamespaces.Table(), processMarkupCompatibility: false);
            OfficeXmlUtf8Writer? scopedWriter = grid.PreserveSourceMarkup ? new OfficeXmlUtf8Writer(4096) { Target = destination } : null;
            string? descentPrefix = null;
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (reader.Depth == 1) {
                    var namespaces = grid.RootBesideVirtualRows.Tree!.Namespaces;
                    for (int attribute = 0; attribute < reader.AttributeCount; attribute++) {
                        if (reader.GetAttributeNamespace(attribute, out _) != OfficeXmlNamespaces.Xmlns) continue;
                        string value = reader.GetAttributeValue(attribute);
                        string prefix = reader.GetAttributePrefix(attribute).Length == 0 ? string.Empty : reader.GetAttributeLocalName(attribute);
                        if (value == RowDescentNamespace && prefix.Length != 0) descentPrefix ??= prefix;
                        if (scopedWriter != null) {
                            int uri = OfficeXmlNamespaces.None;
                            int ns = value.Length == 0 ? OfficeXmlNamespaces.None : namespaces.GetId(value, out uri);
                            scopedWriter.PushScope(prefix, ns, uri);
                        }
                    }
                }
                if (reader.Depth != 2) continue;
                if (reader.IsElement(Spreadsheet, "sheetData")) {
                    int start = reader.MarkupStart;
                    string prefix = reader.ElementPrefix;
                    if (!reader.IsEmptyElement) reader.SkipElement();
                    int end = reader.MarkupEnd;
                    destination.Write(reader.Data, 0, start);
                    WriteGrid(destination, grid, prefix, descentPrefix, scopedWriter);
                    destination.Write(reader.Data, end, reader.DataLength - end);
                    return;
                }
                if (!reader.IsEmptyElement) reader.SkipElement();
            }
            throw new InvalidDataException("The worksheet has no sheetData position.");
        }

        private static void WriteGrid(Stream output, ExcelWorksheetGrid grid, string prefix, string? descentPrefix, OfficeXmlUtf8Writer? scopedWriter) {
            if (scopedWriter != null) {
                if (grid.Root.Tree!.TryWriteElementInScope(grid.Root.Node, scopedWriter!)) {
                    scopedWriter!.Flush();
                    return;
                }
                byte[] markup = grid.Root.OuterXmlPreservingMarkup();
                output.Write(markup, 0, markup.Length);
                return;
            }

            int descentNamespace = grid.RootBesideVirtualRows.Tree!.Namespaces.GetId(RowDescentNamespace);
            using var writer = new CompactWriter(output, prefix, descentNamespace, descentPrefix);
            writer.Write(grid);
        }

        private sealed class CompactWriter : IDisposable {
            private readonly Stream _output;
            private readonly StringBuilder _text = new StringBuilder(4_096);
            private readonly string _sheetData;
            private readonly string _row;
            private readonly string _cell;
            private readonly string _formula;
            private readonly string _value;
            private readonly string _inlineString;
            private readonly string _inlineText;
            private readonly int _descentNamespace;
            private readonly string? _descentAttributeName;
            private char[] _chars = Array.Empty<char>();
            private byte[] _bytes = Array.Empty<byte>();

            internal CompactWriter(Stream output, string prefix, int descentNamespace, string? descentPrefix) {
                _output = output;
                _descentNamespace = descentNamespace;
                _descentAttributeName = descentPrefix == null ? null : descentPrefix + ":dyDescent";
                string qualified = prefix.Length == 0 ? string.Empty : prefix + ":";
                _sheetData = qualified + "sheetData";
                _row = qualified + "row";
                _cell = qualified + "c";
                _formula = qualified + "f";
                _value = qualified + "v";
                _inlineString = qualified + "is";
                _inlineText = qualified + "t";
            }

            internal void Write(ExcelWorksheetGrid grid) {
                // Rows that hold only their number and stored cells are written from those, without giving them markup first.
                // Another reader could give those rows or a stored formula markup during the walk, so such changes wait for it.
                using ExcelWorksheetGrid.LazyMarkupScope scope = grid.EnterLazyMarkupChange();
                OfficeXmlNode root = grid.RootBesideVirtualRows;
                if (root.HasAttributes) {
                    ExcelWorksheetGrid complete = grid.Clone();
                    foreach (ExcelGridRow row in complete.Rows) row.Cells();
                    WriteFragment(complete.Root);
                    return;
                }
                _text.Append('<').Append(_sheetData);
                if (root.FirstChild.IsNone && grid.VirtualRowCount == 0) {
                    _text.Append(" />");
                } else {
                    _text.Append('>');
                    int rowIndex = 0;
                    OfficeXmlNode extension = ExcelGridMarkup.TerminalExtension(root);
                    foreach (OfficeXmlNode child in root.Children()) {
                        bool isRow = child.Is(Spreadsheet, "row");
                        if (isRow || child.Equals(extension)) WriteVirtualRows(grid, ref rowIndex);
                        if (isRow) WriteRow(grid.Rows[rowIndex++]);
                        else WriteFragment(child);
                    }
                    WriteVirtualRows(grid, ref rowIndex);
                    AppendEnd(_sheetData);
                }
                Flush();
            }

            private void WriteVirtualRows(ExcelWorksheetGrid grid, ref int rowIndex) {
                while (rowIndex < grid.Rows.Count && grid.Rows[rowIndex] is { IsVirtual: true } row) {
                    string rowNumber = InvariantNumberText.Get(row.EffectiveIndex);
                    _text.Append('<').Append(_row);
                    AppendAttribute("r", rowNumber);
                    WriteRowCells(row, rowNumber);
                    rowIndex++;
                }
            }

            private void WriteRow(ExcelGridRow row) {
                string? descent = row.Markup.Attribute(_descentNamespace, "dyDescent");
                if (HasOtherAttributes(row.Markup, RowAttributes, _descentNamespace)
                    || (descent != null && _descentAttributeName == null)
                    || ExcelGridMarkup.ChildCount(row.Markup) != row.MarkupCellsBesideStoredFormulas.Count) {
                    ExcelGridRow complete = row.Clone();
                    complete.Cells();
                    WriteFragment(complete.Markup);
                    return;
                }
                _text.Append('<').Append(_row);
                foreach (string attribute in RowAttributes) AppendAttribute(attribute, row.Markup.Attribute(attribute));
                if (descent != null) {
                    AppendAttribute(_descentAttributeName!, descent);
                }

                WriteRowCells(row, row.CompactCount == 0 ? string.Empty : row.Markup.Attribute("r")
                    ?? row.EffectiveIndex.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }

            private void WriteRowCells(ExcelGridRow row, string rowNumber) {
                if (row.CompactCount == 0 && row.MarkupCellsBesideStoredFormulas.Count == 0) {
                    _text.Append(" />");
                    return;
                }

                _text.Append('>');
                int index = 0;
                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    int preceding = row.CompactsBefore(cell);
                    while (index < preceding) {
                        WriteCell(row.CompactCellAt(index++), rowNumber);
                    }
                    if (!TryWritePlainMarkupCell(cell.Markup)) WriteFragment(cell.Markup);
                }
                while (index < row.CompactCount) WriteCell(row.CompactCellAt(index++), rowNumber);
                AppendEnd(_row);
                if (_text.Length >= 32_768) Flush();
            }

            private bool TryWritePlainMarkupCell(OfficeXmlNode cell) {
                if (HasOtherAttributes(cell, CellAttributes)) return false;
                OfficeXmlNode child = cell.FirstChild;
                OfficeXmlNode formula = default;
                OfficeXmlNode value = default;
                OfficeXmlNode inlineText = default;
                if (child.Is(Spreadsheet, "f")) {
                    formula = child;
                    if (HasOtherAttributes(formula, FormulaAttributes) || formula.FirstChild.Exists) return false;
                    child = child.NextSibling;
                }
                if (child.Is(Spreadsheet, "v")) {
                    value = child;
                    if (value.HasAttributes || value.FirstChild.Exists) return false;
                    child = child.NextSibling;
                }
                bool preservesSpace = false;
                if (child.Is(Spreadsheet, "is")) {
                    inlineText = child.FirstChild;
                    if (child.HasAttributes || !inlineText.Is(Spreadsheet, "t") || inlineText.FirstChild.Exists
                        || inlineText.NextSibling.Exists || !IsPlainText(inlineText, out preservesSpace)) return false;
                    child = child.NextSibling;
                }
                if (child.Exists) return false;

                _text.Append('<').Append(_cell);
                foreach (string attribute in CellAttributes) AppendAttribute(attribute, cell.Attribute(attribute));
                if (formula.IsNone && value.IsNone && inlineText.IsNone) {
                    _text.Append(" />");
                    return true;
                }

                _text.Append('>');
                if (formula.Exists) {
                    _text.Append('<').Append(_formula);
                    foreach (string attribute in FormulaAttributes) AppendAttribute(attribute, formula.Attribute(attribute));
                    AppendLeafContent(_formula, formula.InnerText);
                }
                if (value.Exists) {
                    _text.Append('<').Append(_value);
                    AppendLeafContent(_value, value.InnerText);
                }
                if (inlineText.Exists) AppendInlineText(inlineText.InnerText, preservesSpace);
                AppendEnd(_cell);
                return true;
            }

            /// <summary>Whether a text element has no attribute, or only the one that preserves its outer spaces.</summary>
            private static bool IsPlainText(OfficeXmlNode text, out bool preservesSpace) {
                preservesSpace = text.Attribute(OfficeXmlNamespaces.Xml, "space") == "preserve";
                return text.Tree!.AttributeCountOf(text.Node) == (preservesSpace ? 1 : 0);
            }

            private void AppendInlineText(string text, bool preservesSpace) {
                _text.Append('<').Append(_inlineString).Append("><").Append(_inlineText);
                if (preservesSpace) AppendAttribute("xml:space", "preserve");
                AppendLeafContent(_inlineText, text);
                AppendEnd(_inlineString);
            }

            private void AppendLeafContent(string name, string text) {
                if (text.Length == 0) {
                    _text.Append(" />");
                    return;
                }
                _text.Append('>');
                AppendEscaped(text, attribute: false);
                AppendEnd(name);
            }

            private static bool HasOtherAttributes(OfficeXmlNode node, string[] known, int descentNamespace = -1) {
                var tree = node.Tree!;
                for (int index = 0; index < tree.AttributeCountOf(node.Node); index++) {
                    tree.GetAttributeAt(node.Node, index, out int namespaceId, out string name, out _);
                    if (namespaceId == OfficeXmlNamespaces.None && Array.IndexOf(known, name) >= 0) continue;
                    if (namespaceId == descentNamespace && name == "dyDescent") continue;
                    return true;
                }
                return false;
            }

            private void WriteFragment(OfficeXmlNode node) {
                Flush();
                byte[] markup = node.OuterXmlPreservingMarkup();
                _output.Write(markup, 0, markup.Length);
            }

            private void WriteCell(in ExcelStoredCell cell, string rowNumber) {
                _text.Append('<').Append(_cell).Append(" r=\"");
                AppendColumnLetters(cell.Column);
                _text.Append(rowNumber).Append('"');
                if (cell.HasStyle) _text.Append(" s=\"").Append(InvariantNumberText.Get(cell.Style)).Append('"');
                if (cell.Type != ExcelStoredCellType.Absent) _text.Append(" t=\"").Append(ExcelStoredCell.TypeName(cell.Type)).Append('"');
                if (cell.FormulaText is string formula) {
                    // As TryWritePlainMarkupCell writes the markup an authored formula builds.
                    _text.Append("><").Append(_formula);
                    AppendLeafContent(_formula, formula);
                    AppendEnd(_cell);
                    if (_text.Length >= 32_768) Flush();
                    return;
                }
                if (cell.Value is not string value) {
                    _text.Append(" />");
                    return;
                }

                if (cell.Type == ExcelStoredCellType.InlineString) {
                    _text.Append('>');
                    AppendInlineText(value, cell.PreservesSpace);
                } else {
                    _text.Append("><").Append(_value);
                    AppendLeafContent(_value, value);
                }
                AppendEnd(_cell);
                if (_text.Length >= 32_768) Flush();
            }

            private void AppendAttribute(string name, string? value) {
                if (value == null) return;
                _text.Append(' ').Append(name).Append("=\"");
                AppendEscaped(value, attribute: true);
                _text.Append('"');
            }

            private void AppendColumnLetters(int column) {
                if (column > 26) {
                    int prefix = (column - 1) / 26;
                    if (prefix > 26) _text.Append((char)('A' + (prefix - 1) / 26 - 1));
                    _text.Append((char)('A' + (prefix - 1) % 26));
                }
                _text.Append((char)('A' + (column - 1) % 26));
            }

            private void AppendEscaped(string text, bool attribute) {
                int written = 0;
                for (int index = 0; index < text.Length; index++) {
                    char value = text[index];
                    if (value is >= ' ' and < '\ufffe' and not ('&' or '<' or '>' or '"')) continue;
                    _text.Append(text, written, index - written);
                    written = index + 1;
                    switch (value) {
                        case '&': _text.Append("&amp;"); break;
                        case '<': _text.Append("&lt;"); break;
                        case '>': _text.Append("&gt;"); break;
                        case '"' when attribute: _text.Append("&quot;"); break;
                        case '\r': _text.Append("&#xD;"); break;
                        case '\n' when attribute: _text.Append("&#xA;"); break;
                        case '\t' when attribute: _text.Append("&#x9;"); break;
                        default:
                            if (value < ' ' && value != '\n' && value != '\t' || value >= '\ufffe') {
                                throw new ArgumentException("The text contains a character XML does not allow.", nameof(text));
                            }
                            _text.Append(value);
                            break;
                    }
                }
                _text.Append(text, written, text.Length - written);
            }

            private void AppendEnd(string name) => _text.Append("</").Append(name).Append('>');

            private void Flush() {
                int length = _text.Length;
                if (length == 0) return;
                if (_chars.Length < length) {
                    if (_chars.Length != 0) ArrayPool<char>.Shared.Return(_chars);
                    _chars = ArrayPool<char>.Shared.Rent(length);
                }
                int maximum = Utf8.GetMaxByteCount(length);
                if (_bytes.Length < maximum) {
                    if (_bytes.Length != 0) ExcelArrayPool.Return(_bytes);
                    _bytes = ExcelArrayPool.RentBytes(maximum);
                }
                _text.CopyTo(0, _chars, 0, length);
                int written = Utf8.GetBytes(_chars, 0, length, _bytes, 0);
                _output.Write(_bytes, 0, written);
                _text.Clear();
            }

            public void Dispose() {
                if (_chars.Length != 0) ArrayPool<char>.Shared.Return(_chars);
                if (_bytes.Length != 0) ExcelArrayPool.Return(_bytes);
            }
        }
    }
}
