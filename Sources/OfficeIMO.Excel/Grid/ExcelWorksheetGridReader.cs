using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Reads canonical worksheet XML into compact rows without an object per plain cell.</summary>
    internal static class ExcelWorksheetGridReader {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly byte[] MainNamespaceBytes = Encoding.ASCII.GetBytes(MainNamespace);
        private const string DyDescentNamespaceDeclaration = "xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\"";
        private static readonly UTF8Encoding StrictUtf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
        private const string InlineStringType = "inlineStr";
        private static readonly string[] CellTypes = { "s", "str", "n", "b", "e", InlineStringType };
        private static readonly string[] FormulaTypes = { "normal", "array", "shared", "dataTable" };
        private static readonly string?[] SmallNumbers = new string?[10000];

        /// <param name="stream">The worksheet part.</param>
        /// <param name="maximumCharacters">The part's character limit, or 0 for none.</param>
        /// <param name="compatibilityTarget">The Office version whose markup-compatibility branches apply.</param>
        /// <param name="rowCellSlack">
        /// Free stored-cell slots each read row keeps, for a caller that is about to write that many cells into every row
        /// (the cells of inserted columns), so those writes do not regrow the rows.
        /// </param>
        internal static (ExcelWorksheetGrid Grid, byte[] WorksheetShell, int EmptyCellStyles, string? FirstEmptyCellStyle) Load(
            Stream stream, long maximumCharacters = 0, OfficeOpenXmlFileFormatVersion? compatibilityTarget = null, int rowCellSlack = 0) {
            if (maximumCharacters > 0) return LoadWithCharacterLimit(stream, maximumCharacters, compatibilityTarget, rowCellSlack);
            var buffer = new ExcelPartBuffer();
            try {
                buffer.ReadFrom(stream);
                if (buffer.ContentLength == 0) {
                    return (new ExcelWorksheetGrid(new OfficeXmlNamespaces.Table()), Array.Empty<byte>(), 0, null);
                }
                var xml = new ReadOnlySpan<byte>(buffer.Buffer, 0, buffer.ContentLength);
                if (compatibilityTarget == null
                    && TryFindGrid(xml, out int rootStart, out int gridStart, out Tags tags, out bool dyDescentDeclared, out bool gridIsEmpty)
                    && IsFirstDirectGrid(buffer.Buffer, gridStart, gridIsEmpty ? tags.EmptyGrid.Length : tags.GridStart.Length)) {
                    var grid = new ExcelWorksheetGrid(new OfficeXmlNamespaces.Table());
                    // An empty grid, as a new worksheet has, is already the shell's own.
                    if (gridIsEmpty) return (grid, xml.Slice(rootStart).ToArray(), 0, null);
                    var reader = new GridReader(xml, gridStart + tags.GridStart.Length, tags, dyDescentDeclared, rowCellSlack);
                    if (reader.TryReadRows(grid)) {
                        byte[] emptyGrid = Encoding.ASCII.GetBytes(tags.EmptyGrid);
                        byte[] shell = new byte[gridStart - rootStart + emptyGrid.Length + buffer.ContentLength - reader.Position];
                        xml.Slice(rootStart, gridStart - rootStart).CopyTo(shell);
                        emptyGrid.CopyTo(shell, gridStart - rootStart);
                        xml.Slice(reader.Position).CopyTo(shell.AsSpan(gridStart - rootStart + emptyGrid.Length));
                        return (grid, shell, reader.EmptyStyleCells, reader.FirstEmptyStyleCell);
                    }
                }

                byte[] bytes = NeedsXmlTranscoding(xml) ? TranscodeXml(buffer.Buffer, buffer.ContentLength) : xml.ToArray();
                return ReadWorksheetXml(bytes, compatibilityTarget);
            } finally {
                buffer.Release();
            }
        }

        private static (ExcelWorksheetGrid Grid, byte[] WorksheetShell, int EmptyCellStyles, string? FirstEmptyCellStyle) LoadWithCharacterLimit(
            Stream source, long maximumCharacters, OfficeOpenXmlFileFormatVersion? compatibilityTarget, int rowCellSlack) {
            long maximumBytes = maximumCharacters > (long.MaxValue - 4) / 4 ? long.MaxValue : maximumCharacters * 4 + 4;
            // Reading stops past the most bytes the limit can cover, so the XML reader reports every part over the limit alike.
            using var data = new MemoryStream();
            var chunk = new byte[81920];
            int read;
            while (data.Length <= maximumBytes && (read = source.Read(chunk, 0, chunk.Length)) > 0) data.Write(chunk, 0, read);
            data.Position = 0;
            if (data.Length != 0) {
                using XmlReader reader = XmlReader.Create(data, new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit,
                    MaxCharactersInDocument = maximumCharacters
                });
                while (reader.Read()) { }
            }
            data.Position = 0;
            return Load(data, compatibilityTarget: compatibilityTarget, rowCellSlack: rowCellSlack);
        }

        private static bool IsFirstDirectGrid(byte[] xml, int start, int tagLength) {
            // Only the header is needed to verify the fast reader's candidate. A matching spelling inside
            // an extension or an AlternateContent branch does not identify the live worksheet grid.
            var reader = new OfficeXmlPullReader(xml, start + tagLength, new OfficeXmlNamespaces.Table(), processMarkupCompatibility: false);
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (reader.MarkupStart == start) return reader.Depth == 2 && reader.IsElement(Spreadsheet, "sheetData");
                if (reader.Depth == 2 && reader.IsElement(Spreadsheet, "sheetData")) return false;
            }
            return false;
        }

        private static bool NeedsXmlTranscoding(ReadOnlySpan<byte> xml) {
            int start = xml.StartsWith(new byte[] { 0xEF, 0xBB, 0xBF }) ? 3 : 0;
            if (!GridReader.Matches(xml, start, "<?xml ")) return false;
            int end = xml.Slice(start).IndexOf((byte)'>');
            if (end < 0) return false;
            string declaration = Encoding.ASCII.GetString(xml.Slice(start, end).ToArray());
            int encoding = declaration.IndexOf("encoding", StringComparison.Ordinal);
            if (encoding < 0) return false;
            int quote = declaration.IndexOfAny(new[] { '"', '\'' }, encoding);
            return quote >= 0 && !declaration.AsSpan(quote + 1).StartsWith("utf-8".AsSpan(), StringComparison.OrdinalIgnoreCase);
        }

        private static byte[] TranscodeXml(byte[] xml, int length) {
            using var input = new MemoryStream(xml, 0, length, writable: false);
            using var reader = XmlReader.Create(input, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            using var output = new MemoryStream();
            using (var writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = StrictUtf8, NewLineHandling = NewLineHandling.Entitize })) {
                writer.WriteNode(reader, defattr: false);
            }
            return output.ToArray();
        }

        private static (ExcelWorksheetGrid Grid, byte[] WorksheetShell, int EmptyCellStyles, string? FirstEmptyCellStyle) ReadWorksheetXml(
            byte[] xml, OfficeOpenXmlFileFormatVersion? compatibilityTarget) {
            OfficeXmlTree tree = OfficeXmlTree.Parse(xml, xml.Length, new OfficeXmlNamespaces.Table());
            var worksheet = new OfficeXmlNode(tree, tree.Root);
            if (!worksheet.Is(Spreadsheet, "worksheet")) throw new InvalidDataException("The part does not contain a worksheet.");

            if (compatibilityTarget is OfficeOpenXmlFileFormatVersion target) {
                SelectApplicableChildren(worksheet, target);
            }
            OfficeXmlNode sheetData = worksheet.Child(Spreadsheet, "sheetData");
            if (sheetData.IsNone) {
                sheetData = ExcelSheet.InsertWorksheetElement(worksheet, "sheetData");
            }

            // The typed writer handles ordinary parsed cells too. Markup whose XML spelling matters is kept as read.
            ReadOnlySpan<byte> source = xml;
            int firstInstruction = source.IndexOf("<?"u8);
            bool preserveSourceMarkup = source.IndexOf("<!--"u8) >= 0 || source.IndexOf("<![CDATA["u8) >= 0
                || firstInstruction >= 0 && (!source.Slice(firstInstruction).StartsWith("<?xml "u8)
                    || firstInstruction != source.LastIndexOf("<?"u8));
            var grid = new ExcelWorksheetGrid(sheetData, preserveSourceMarkup: preserveSourceMarkup);
            int emptyCellStyles = 0;
            string? firstEmptyCellStyle = null;
            foreach (OfficeXmlNode rowNode in sheetData.Children(Spreadsheet, "row")) {
                ExcelGridRow row = grid.AdoptRow(rowNode);
                int previousColumn = 0;
                foreach (OfficeXmlNode cell in rowNode.Children(Spreadsheet, "c")) {
                    row.AdoptMarkupCell(cell);
                    if (!ExcelA1.TryParseCellReferenceFast(cell.Attribute("r"), out _, out int column)
                        || column <= previousColumn) row.HasOrderedCells = false;
                    previousColumn = column;
                    if (cell.Attribute("s") != "") continue;

                    emptyCellStyles++;
                    firstEmptyCellStyle ??= cell.Attribute("r") ?? "row " + rowNode.Attribute("r");
                    cell.RemoveAttribute("s");
                }
            }

            // This is the metadata shell for parts that still manage their non-grid markup separately.
            worksheet.InsertBefore(worksheet.CreateElement(Spreadsheet, "sheetData"), sheetData);
            sheetData.Remove();
            using var shell = new MemoryStream();
            var writer = new OfficeXmlUtf8Writer(4096) { Target = shell };
            tree.TryWriteElementInScope(worksheet.Node, writer);
            writer.Flush();
            return (grid, shell.ToArray(), emptyCellStyles, firstEmptyCellStyle);
        }

        private static void SelectApplicableChildren(OfficeXmlNode container, OfficeOpenXmlFileFormatVersion target, int depth = 0) {
            if (depth >= 32) throw new XmlException("Worksheet compatibility markup is nested too deeply.");
            const int compatibility = OfficeXmlNamespaces.MarkupCompatibility;
            for (OfficeXmlNode child = container.FirstChild; child.Exists;) {
                OfficeXmlNode next = child.NextSibling;
                if (child.Is(compatibility, "AlternateContent")) {
                    OfficeXmlNode branch = ExcelSheet.GetWorksheetCompatibilityBranch(child, target);
                    SelectApplicableChildren(branch, target, depth + 1);
                    while (branch.FirstChild is { Exists: true } selected) {
                        selected.Remove();
                        container.InsertBefore(selected, child);
                    }
                    child.Remove();
                } else if (child.NamespaceId == Spreadsheet && child.LocalName is "sheetData" or "row" or "c" or "is" or "r") {
                    SelectApplicableChildren(child, target, depth + 1);
                }
                child = next;
            }
        }

        private static bool TryFindGrid(ReadOnlySpan<byte> xml, out int rootStart, out int gridStart, out Tags tags, out bool dyDescentDeclared,
            out bool emptyGrid) {
            rootStart = gridStart = 0;
            tags = null!;
            dyDescentDeclared = false;
            emptyGrid = false;
            int position = xml.Length >= 3 && xml[0] == 0xEF && xml[1] == 0xBB && xml[2] == 0xBF ? 3 : 0;
            if (GridReader.Matches(xml, position, "<?xml ")) {
                int end = xml.Slice(position).IndexOf((byte)'>');
                if (end < 0) return false;
                string declaration = Encoding.ASCII.GetString(xml.Slice(position, end).ToArray());
                int encoding = declaration.IndexOf("encoding=", StringComparison.Ordinal);
                if (encoding >= 0 && declaration.IndexOf("utf-8", encoding, StringComparison.OrdinalIgnoreCase) != encoding + 10) return false;
                position += end + 1;
            }
            while (position < xml.Length && (xml[position] == (byte)'\r' || xml[position] == (byte)'\n')) position++;

            int rootEnd = xml.Slice(position).IndexOf((byte)'>');
            if (rootEnd < 0) return false;
            string root = Encoding.UTF8.GetString(xml.Slice(position, rootEnd).ToArray());
            if (root.StartsWith("<worksheet", StringComparison.Ordinal)) {
                if (root.IndexOf("xmlns=\"" + MainNamespace + "\"", StringComparison.Ordinal) < 0) return false;
                tags = Tags.Unprefixed;
            } else if (root.StartsWith("<x:worksheet", StringComparison.Ordinal)) {
                if (root.IndexOf("xmlns:x=\"" + MainNamespace + "\"", StringComparison.Ordinal) < 0) return false;
                tags = Tags.XPrefixed;
            } else {
                return false;
            }

            gridStart = xml.Slice(position).IndexOf(tags.GridStart);
            int empty = xml.Slice(position).IndexOf(tags.EmptyGridBytes);
            if (empty >= 0 && (gridStart < 0 || empty < gridStart)) {
                gridStart = empty;
                emptyGrid = true;
            }
            if (gridStart < 0) return false;
            ReadOnlySpan<byte> header = xml.Slice(position, gridStart);
            // A comment, CDATA section or processing instruction could hide or fake the grid's start tag.
            if (header.IndexOf(new[] { (byte)'<', (byte)'!' }) >= 0 || header.IndexOf(new[] { (byte)'<', (byte)'?' }) >= 0) return false;
            dyDescentDeclared = root.IndexOf(DyDescentNamespaceDeclaration, StringComparison.Ordinal) >= 0;
            rootStart = position;
            gridStart += position;
            return true;
        }

        /// <summary>The start and end tags of the grid in the two forms spreadsheet writers use for the main namespace.</summary>
        private sealed class Tags {
            internal static readonly Tags Unprefixed = new Tags(string.Empty);
            internal static readonly Tags XPrefixed = new Tags("x:");

            private Tags(string prefix) {
                GridStart = Bytes("<" + prefix + "sheetData>");
                EmptyGrid = "<" + prefix + "sheetData/>";
                EmptyGridBytes = Bytes(EmptyGrid);
                GridEnd = Bytes("</" + prefix + "sheetData>");
                Row = Bytes("<" + prefix + "row");
                RowEnd = Bytes("</" + prefix + "row>");
                Cell = Bytes("<" + prefix + "c");
                CellEnd = Bytes("</" + prefix + "c>");
                Formula = Bytes("<" + prefix + "f");
                FormulaEnd = Bytes("</" + prefix + "f>");
                Value = Bytes("<" + prefix + "v>");
                ValueEnd = Bytes("</" + prefix + "v>");
                InlineString = Bytes("<" + prefix + "is>");
                InlineStringEnd = Bytes("</" + prefix + "is>");
                Text = Bytes("<" + prefix + "t");
                TextEnd = Bytes("</" + prefix + "t>");
                ValueAndCellEnd = Bytes("</" + prefix + "v></" + prefix + "c>");
            }

            private static byte[] Bytes(string ascii) => Encoding.ASCII.GetBytes(ascii);

            internal byte[] GridStart { get; }
            internal string EmptyGrid { get; }
            internal byte[] EmptyGridBytes { get; }
            internal byte[] GridEnd { get; }
            internal byte[] Row { get; }
            internal byte[] RowEnd { get; }
            internal byte[] Cell { get; }
            internal byte[] CellEnd { get; }
            internal byte[] Formula { get; }
            internal byte[] FormulaEnd { get; }
            internal byte[] Value { get; }
            internal byte[] ValueEnd { get; }
            internal byte[] InlineString { get; }
            internal byte[] InlineStringEnd { get; }
            internal byte[] Text { get; }
            internal byte[] TextEnd { get; }
            internal byte[] ValueAndCellEnd { get; }
        }

        private ref struct GridReader {
            private readonly ReadOnlySpan<byte> _xml;
            private readonly Tags _tags;
            private readonly bool _dyDescentDeclared;
            private readonly int _rowCellSlack;
            private int _position;
            private string? _spans;
            private ExcelStoredCell[]? _rowCells;
            private int _rowCellCount;
            private int _rowNumber;
            private int _lastStoredColumn;
            private int _formulasWithoutValue;
            private const int FirstMeasuredRows = 32;
            private const int MeasuredRowsFactor = 16;
            internal int EmptyStyleCells;
            internal string? FirstEmptyStyleCell;

            internal GridReader(ReadOnlySpan<byte> xml, int position, Tags tags, bool dyDescentDeclared, int rowCellSlack) {
                _xml = xml;
                _rowCellSlack = rowCellSlack;
                _position = position;
                _tags = tags;
                _dyDescentDeclared = dyDescentDeclared;
                _rowCells = new ExcelStoredCell[64];
                _rowCellCount = 0;
                _rowNumber = 0;
                _lastStoredColumn = 0;
                _formulasWithoutValue = 0;
                EmptyStyleCells = 0;
                FirstEmptyStyleCell = null;
            }

            internal int Position => _position;

            internal bool TryReadRows(ExcelWorksheetGrid rows) {
                int start = _position, rowsRead = 0, measureAt = FirstMeasuredRows;
                while (true) {
                    if (Skip(_tags.GridEnd)) return true;
                    if (rowsRead++ == measureAt) {
                        // The rows so far show how much markup storage the rest needs, which then grows once.
                        rows.Root.Tree!.EnsureCapacityForRest(_position - start, _xml.Length - start, MeasuredRowsFactor, _formulasWithoutValue * 2);
                        measureAt *= MeasuredRowsFactor;
                    }
                    if (!Skip(_tags.Row)) return false;
                    ExcelGridRow row = rows.AppendRow();
                    _rowCellCount = 0;
                    _rowNumber = 0;
                    _lastStoredColumn = 0;
                    if (!TryReadRowAttributes(row, out bool hasCells)) return false;
                    if (hasCells) {
                        while (!Skip(_tags.RowEnd)) {
                            if (!Skip(_tags.Cell) || !TryReadValueCell() && !TryReadCell(row)) return false;
                        }
                    }
                    if (_rowCellCount > 0) {
                        var cells = new ExcelStoredCell[_rowCellCount + _rowCellSlack];
                        Array.Copy(_rowCells!, cells, _rowCellCount);
                        row.TakeCompactCells(cells, _rowCellCount);
                    }
                }
            }

            private bool TryReadRowAttributes(ExcelGridRow row, out bool hasContent) {
                while (TryReadAttribute(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value, out hasContent, out bool done)) {
                    if (done) return true;
                    if (Is(name, "r"u8)) {
                        if (row.Markup.HasAttribute("r")) return false;
                        row.Markup.SetAttribute("r", Number(value));
                        // Stored cells take their row from the row element, so they need a canonical row index.
                        _rowNumber = TryReadCanonicalIndex(value, out uint rowNumber) && rowNumber > 0 && rowNumber <= ExcelA1.MaxRows ? (int)rowNumber : 0;
                    }
                    else if (Is(name, "spans"u8)) { if (row.Markup.HasAttribute("spans")) return false; row.Markup.SetAttribute("spans", Spans(value)); }
                    else if (Is(name, "s"u8)) { if (row.Markup.HasAttribute("s")) return false; row.Markup.SetAttribute("s", Number(value)); }
                    else if (Is(name, "customFormat"u8)) { if (row.Markup.HasAttribute("customFormat")) return false; row.Markup.SetAttribute("customFormat", Text(value)); }
                    else if (Is(name, "ht"u8)) { if (row.Markup.HasAttribute("ht")) return false; row.Markup.SetAttribute("ht", Text(value)); }
                    else if (Is(name, "hidden"u8)) { if (row.Markup.HasAttribute("hidden")) return false; row.Markup.SetAttribute("hidden", Text(value)); }
                    else if (Is(name, "customHeight"u8)) { if (row.Markup.HasAttribute("customHeight")) return false; row.Markup.SetAttribute("customHeight", Text(value)); }
                    else if (Is(name, "x14ac:dyDescent"u8)) { if (!_dyDescentDeclared || row.Markup.Attributes().Any(attribute => attribute.LocalName == "dyDescent")) return false; int descent = row.Markup.Tree!.Namespaces.GetId("http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"); row.Markup.SetAttribute(descent, "dyDescent", Text(value)); }
                    else return false;
                }
                hasContent = false;
                return false;
            }

            /// <summary>
            /// Reads a value cell written the way spreadsheet writers write it: a canonical reference first, then the style and
            /// type, then one value. Returns false without moving for every other cell, which <see cref="TryReadCell"/> reads.
            /// </summary>
            private bool TryReadValueCell() {
                ReadOnlySpan<byte> xml = _xml;
                int position = _position;
                if (_rowNumber <= 0 || At(xml, position) != ' ' || At(xml, position + 1) != 'r'
                    || At(xml, position + 2) != '=' || At(xml, position + 3) != '"') return false;
                int start = position += 4;
                int column = 0, character;
                while ((uint)(character = At(xml, position) - 'A') <= 25U) {
                    column = column * 26 + character + 1;
                    if (++position - start > 3) return false;
                }
                if (position == start || column > ExcelA1.MaxColumns || column <= _lastStoredColumn || At(xml, position) == '0') return false;
                int row = 0;
                start = position;
                while ((uint)(character = At(xml, position) - '0') <= 9U) {
                    row = row * 10 + character;
                    if (++position - start > 7) return false;
                }
                if (row != _rowNumber || At(xml, position++) != '"') return false;

                bool hasStyle = false;
                uint style = 0U;
                ExcelStoredCellType type = ExcelStoredCellType.Absent;
                while (At(xml, position) == ' ') {
                    int name = At(xml, position + 1);
                    if (At(xml, position + 2) != '=' || At(xml, position + 3) != '"') return false;
                    position += 4;
                    if (name == 's' && !hasStyle) {
                        hasStyle = true;
                        start = position;
                        while ((uint)(character = At(xml, position) - '0') <= 9U) {
                            style = style * 10U + (uint)character;
                            if (++position - start > 9) return false;
                        }
                        if (position == start || (position - start > 1 && xml[start] == (byte)'0')) return false;
                    } else if (name == 't' && type == ExcelStoredCellType.Absent) {
                        switch (At(xml, position++)) {
                            case 'n': type = ExcelStoredCellType.Number; break;
                            case 'b': type = ExcelStoredCellType.Boolean; break;
                            case 'e': type = ExcelStoredCellType.Error; break;
                            case 's':
                                type = ExcelStoredCellType.SharedString;
                                if (At(xml, position) == 't' && At(xml, position + 1) == 'r') {
                                    type = ExcelStoredCellType.String;
                                    position += 2;
                                }
                                break;
                            case 'i' when xml.Slice(position).StartsWith("nlineStr"u8):
                                type = ExcelStoredCellType.InlineString;
                                position += "nlineStr".Length;
                                break;
                            default: return false;
                        }
                    } else {
                        return false;
                    }
                    if (At(xml, position++) != '"') return false;
                }

                ExcelStoredCell cell;
                if (type == ExcelStoredCellType.InlineString) {
                    if (At(xml, position++) != '>') return false;
                    int cellStart = _position;
                    _position = position;
                    if (!Skip(_tags.InlineString) || !TryReadInlineText(out string? text, out bool preservesSpace) || !Skip(_tags.CellEnd)) {
                        _position = cellStart;
                        return false;
                    }
                    position = _position;
                    cell = ExcelStoredCell.Inline(column, style, hasStyle, text!, preservesSpace);
                } else if (At(xml, position) == '/' && At(xml, position + 1) == '>') {
                    position += 2;
                    cell = new ExcelStoredCell(column, style, hasStyle, type, null);
                } else {
                    if (At(xml, position++) != '>' || !xml.Slice(position).StartsWith(_tags.Value)) return false;
                    position += _tags.Value.Length;
                    if (type is ExcelStoredCellType.Absent or ExcelStoredCellType.Number or ExcelStoredCellType.SharedString
                        && ExcelCanonicalNumber.TryReadPrefix(xml, position, out double number, out int end)
                        && xml.Slice(end).StartsWith(_tags.ValueAndCellEnd)) {
                        position = end + _tags.ValueAndCellEnd.Length;
                        cell = new ExcelStoredCell(column, style, hasStyle, type, number);
                    } else {
                        int cellStart = _position;
                        _position = position;
                        if (!TryReadText(_tags.ValueEnd, out string? text) || !Skip(_tags.CellEnd)) {
                            _position = cellStart;
                            return false;
                        }
                        position = _position;
                        cell = new ExcelStoredCell(column, style, hasStyle, type, text);
                    }
                }
                if (_rowCellCount == _rowCells!.Length) Array.Resize(ref _rowCells, _rowCells.Length * 2);
                _rowCells[_rowCellCount++] = cell;
                _lastStoredColumn = column;
                _position = position;
                return true;
            }

            // Past the end reads as zero, which no markup character is.
            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
            private static int At(ReadOnlySpan<byte> xml, int position) => (uint)position < (uint)xml.Length ? xml[position] : 0;

            private bool TryReadCell(ExcelGridRow row) {
                bool hasContent;
                // Duplicates are tracked locally: one pass can check every cell attribute.
                bool reference = false, style = false, type = false;
                ReadOnlySpan<byte> referenceText = default, styleText = default;
                string? cellType = null;
                while (true) {
                    if (!TryReadAttribute(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value, out hasContent, out bool done)) return false;
                    if (done) break;
                    if (name.Length != 1) return false;
                    if (name[0] == (byte)'r') {
                        if (reference) return false;
                        reference = true;
                        referenceText = value;
                    } else if (name[0] == (byte)'s') {
                        if (style) return false;
                        style = true;
                        styleText = value;
                    } else if (name[0] == (byte)'t') {
                        if (type || Known(value, CellTypes) is not string known) return false;
                        type = true;
                        cellType = known;
                    } else {
                        return false;
                    }
                }

                bool hasFormula = hasContent && Skip(_tags.Formula);
                // Versions up to 4.1 saved a calculated formula under a prefix it declared itself.
                bool selfPrefixed = hasContent && !hasFormula && ReferenceEquals(_tags, Tags.Unprefixed) && Skip(Tags.XPrefixed.Formula);
                hasFormula |= selfPrefixed;
                int column = 0;
                uint styleIndex = 0;
                bool isInline = ReferenceEquals(cellType, InlineStringType);
                if (!hasFormula
                    // An inline string cell without the element is kept as read.
                    && (!isInline || hasContent && _xml.Slice(_position).StartsWith(_tags.InlineString))
                    && TryReadStoredColumn(referenceText, _rowNumber, out column)
                    && column > _lastStoredColumn
                    && (!style || TryReadCanonicalIndex(styleText, out styleIndex))) {
                    if (_rowCellCount == _rowCells!.Length) Array.Resize(ref _rowCells, _rowCells.Length * 2);
                    if (isInline) {
                        Skip(_tags.InlineString);
                        if (!TryReadInlineText(out string? inlineText, out bool preservesSpace) || !Skip(_tags.CellEnd)) return false;
                        _rowCells[_rowCellCount++] = ExcelStoredCell.Inline(column, styleIndex, style, inlineText!, preservesSpace);
                        _lastStoredColumn = column;
                        return true;
                    }
                    string? text = null;
                    bool hasValue = false;
                    if (hasContent) {
                        if (Skip(_tags.Value)) {
                            if (!TryReadText(_tags.ValueEnd, out text)) return false;
                            hasValue = true;
                        }
                        if (!Skip(_tags.CellEnd)) return false;
                    }
                    ExcelStoredCell.TryGetType(cellType, out ExcelStoredCellType storedType);
                    _rowCells[_rowCellCount++] = new ExcelStoredCell(column, styleIndex, style, storedType, hasValue ? text : null);
                    _lastStoredColumn = column;
                    return true;
                }

                OfficeXmlNode cell = row.Markup.CreateElement(Spreadsheet, "c");
                if (reference) cell.SetAttribute("r", Text(referenceText));
                if (style) {
                    cell.SetAttribute("s", Number(styleText));
                    // An empty style never qualifies for the stored branch above, so only DOM cells are checked.
                    if (styleText.IsEmpty) CountEmptyStyle(reference ? referenceText : default);
                }
                if (type) cell.SetAttribute("t", cellType);
                if (hasContent) {
                    if (hasFormula && !TryReadFormula(cell, selfPrefixed)) return false;
                    if (Skip(_tags.Value)) {
                        if (!TryReadText(_tags.ValueEnd, out string? text)) return false;
                        cell.Append(cell.CreateElement(Spreadsheet, "v")).SetInnerText(text!);
                    } else if (hasFormula) {
                        // Such a workbook is calculated next, which adds a value element with its text and the value type.
                        _formulasWithoutValue++;
                        if (!type) cell.Tree!.ReserveAttribute(cell.Node);
                    } else if (isInline && Skip(_tags.InlineString) && !TryReadInlineText(cell)) {
                        return false;
                    }
                    if (!Skip(_tags.CellEnd)) return false;
                }
                row.AddMarkupCell(cell).CompactBefore = _rowCellCount;
                // Writers merge a row's stored and DOM cells by column. A DOM cell whose column is not canonical, or
                // cells out of column order, keep the rest of the row in the DOM so that order is kept as read.
                if (TryReadStoredColumn(referenceText, _rowNumber, out int domColumn) && domColumn > _lastStoredColumn) {
                    _lastStoredColumn = domColumn;
                } else {
                    _lastStoredColumn = int.MaxValue;
                    row.HasOrderedCells = false;
                }
                return true;
            }

            private void CountEmptyStyle(ReadOnlySpan<byte> referenceText) {
                if (EmptyStyleCells++ == 0) {
                    FirstEmptyStyleCell = referenceText.IsEmpty
                        ? (_rowNumber > 0 ? "row " + _rowNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) : null)
                        : Text(referenceText);
                }
            }

            /// <summary>
            /// Reads a canonical reference (upper-case column letters, then the row number without leading zeros) on
            /// the current row, which a stored cell rebuilds exactly from its column and row.
            /// </summary>
            private static bool TryReadStoredColumn(ReadOnlySpan<byte> reference, int rowNumber, out int column) {
                column = 0;
                if (rowNumber <= 0 || reference.IsEmpty) return false;
                int index = 0;
                while (index < reference.Length && reference[index] >= (byte)'A' && reference[index] <= (byte)'Z') {
                    column = column * 26 + reference[index] - 'A' + 1;
                    if (++index > 3) return false;
                }
                if (index == 0 || column > ExcelA1.MaxColumns || index == reference.Length || reference[index] == (byte)'0') return false;
                long row = 0;
                for (; index < reference.Length; index++) {
                    byte digit = reference[index];
                    if (digit < (byte)'0' || digit > (byte)'9') return false;
                    row = row * 10 + digit - '0';
                    if (row > ExcelA1.MaxRows) return false;
                }
                return row == rowNumber;
            }

            /// <summary>Reads a non-negative integer written without leading zeros, the form a save writes back.</summary>
            private static bool TryReadCanonicalIndex(ReadOnlySpan<byte> text, out uint value) {
                value = 0;
                if (text.IsEmpty || text.Length > 9 || (text[0] == (byte)'0' && text.Length > 1)) return false;
                foreach (byte digit in text) {
                    if (digit < (byte)'0' || digit > (byte)'9') return false;
                    value = value * 10 + (uint)(digit - '0');
                }
                return true;
            }

            /// <summary>Reads the one <c>t</c> element of an inline string; rich text stays with the XML reader.</summary>
            private bool TryReadInlineText(OfficeXmlNode cell) {
                if (!TryReadInlineText(out string? text, out bool preservesSpace)) return false;
                OfficeXmlNode inline = cell.CreateElement(Spreadsheet, "is");
                OfficeXmlNode textElement = inline.CreateElement(Spreadsheet, "t");
                if (preservesSpace) textElement.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                if (text!.Length != 0) textElement.SetInnerText(text);
                inline.Append(textElement);
                cell.Append(inline);
                return true;
            }

            /// <summary>Reads what follows the start tag of an inline string that holds one <c>t</c> element, to its end tag.</summary>
            private bool TryReadInlineText(out string? text, out bool preservesSpace) {
                text = null;
                preservesSpace = false;
                if (!Skip(_tags.Text)) return false;
                bool hasContent;
                while (true) {
                    if (!TryReadAttribute(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value, out hasContent, out bool done)) return false;
                    if (done) break;
                    if (preservesSpace || !Is(name, "xml:space"u8) || !Is(value, "preserve"u8)) return false;
                    preservesSpace = true;
                }
                if (!hasContent || Skip(_tags.TextEnd)) text = string.Empty;
                else if (!TryReadText(_tags.TextEnd, out text, keepsOuterSpace: true, keepsBlank: preservesSpace)) return false;
                return Skip(_tags.InlineStringEnd);
            }

            private bool TryReadFormula(OfficeXmlNode cell, bool selfPrefixed) {
                OfficeXmlNode formula = cell.CreateElement(Spreadsheet, "f");
                bool hasContent;
                bool type = false, reference = false, sharedIndex = false, calculate = false, declared = false;
                while (true) {
                    if (!TryReadAttribute(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value, out hasContent, out bool done)) return false;
                    if (done) break;
                    if (Is(name, "t"u8)) {
                        if (type || Known(value, FormulaTypes) is not string formulaType) return false;
                        type = true;
                        formula.SetAttribute("t", formulaType);
                    } else if (Is(name, "ref"u8)) {
                        if (reference) return false;
                        reference = true;
                        formula.SetAttribute("ref", Text(value));
                    } else if (Is(name, "si"u8)) {
                        if (sharedIndex) return false;
                        sharedIndex = true;
                        formula.SetAttribute("si", Number(value));
                    } else if (Is(name, "ca"u8)) {
                        if (calculate) return false;
                        calculate = true;
                        // Those versions wrote the default out for every calculated formula.
                        if (!selfPrefixed || !Is(value, "0"u8)) formula.SetAttribute("ca", Text(value));
                    } else if (selfPrefixed && Is(name, "xmlns:x"u8)) {
                        if (declared || !Is(value, MainNamespaceBytes)) return false;
                        declared = true;
                    } else {
                        return false;
                    }
                }

                if (selfPrefixed && !declared) return false;
                if (hasContent) {
                    if (!TryReadText(selfPrefixed ? Tags.XPrefixed.FormulaEnd : _tags.FormulaEnd, out string? text)) return false;
                    formula.SetInnerText(text!);
                }
                cell.Append(formula);
                return true;
            }

            /// <summary>Reads one attribute, or the end of the start tag, which sets <paramref name="done"/>.</summary>
            private bool TryReadAttribute(out ReadOnlySpan<byte> name, out ReadOnlySpan<byte> value, out bool hasContent, out bool done) {
                name = value = default;
                hasContent = done = false;
                if (_position >= _xml.Length) return false;
                byte next = _xml[_position];
                if (next == (byte)'>') { _position++; hasContent = done = true; return true; }
                if (next == (byte)'/') { done = true; return Skip("/>"u8); }
                if (next != (byte)' ') return false;
                _position++;
                // The writers here end an empty element with a space before its slash.
                if (Skip("/>"u8)) { done = true; return true; }

                int equals = _xml.Slice(_position).IndexOf((byte)'=');
                if (equals <= 0 || _position + equals + 1 >= _xml.Length || _xml[_position + equals + 1] != (byte)'"') return false;
                name = _xml.Slice(_position, equals);
                int start = _position + equals + 2;
                int length = _xml.Slice(start).IndexOf((byte)'"');
                if (length < 0) return false;
                value = _xml.Slice(start, length);
                foreach (byte character in value) {
                    // Escapes and whitespace normalization stay with the XML reader, as does anything outside ASCII.
                    if (character < 0x20 || character >= 0x7F || character == (byte)'<' || character == (byte)'&') return false;
                }
                _position = start + length + 1;
                return true;
            }

            private bool TryReadText(byte[] endTag, out string? text, bool keepsOuterSpace = false, bool keepsBlank = false) {
                text = null;
                int length = _xml.Slice(_position).IndexOf((byte)'<');
                if (length <= 0) return false;
                ReadOnlySpan<byte> raw = _xml.Slice(_position, length);
                bool escaped = false, ascii = true, blank = true;
                foreach (byte character in raw) {
                    // A raw '>' could close "]]>", and a carriage return would need XML line-end normalization.
                    if ((character < 0x20 && character != (byte)'\t' && character != (byte)'\n') || character == 0x7F || character == (byte)'>') return false;
                    if (character == (byte)'&') escaped = true;
                    if (character > 0x7F) ascii = false;
                    if (character > (byte)' ') blank = false;
                }
                if (blank && !keepsBlank || !keepsOuterSpace && (raw[0] <= (byte)' ' || raw[raw.Length - 1] <= (byte)' ')) return false;
                _position += length;
                if (!Skip(endTag)) return false;
                text = ascii ? Number(raw) : TryReadUtf8(raw);
                if (escaped && text != null) text = TryDecode(text);
                return text != null;
            }

            /// <summary>Text outside ASCII; null for bytes or characters XML does not allow, which the XML reader reports.</summary>
            private static string? TryReadUtf8(ReadOnlySpan<byte> raw) {
                string text;
                try {
#if NET5_0_OR_GREATER
                    text = StrictUtf8.GetString(raw);
#else
                    text = StrictUtf8.GetString(raw.ToArray());
#endif
                } catch (DecoderFallbackException) {
                    return null;
                }
                return text.IndexOf('\uFFFE') < 0 && text.IndexOf('\uFFFF') < 0 ? text : null;
            }

            private static string? TryDecode(string raw) {
                var text = new StringBuilder(raw.Length);
                int copied = 0;
                for (int index = raw.IndexOf('&'); index >= 0; index = raw.IndexOf('&', copied)) {
                    int end = raw.IndexOf(';', index);
                    if (end < 0) return null;
                    char? character = raw.Substring(index + 1, end - index - 1) switch {
                        "quot" => '"',
                        "amp" => '&',
                        "lt" => '<',
                        "gt" => '>',
                        "apos" => '\'',
                        // The line breaks and tabs of cell text, as writers spell them.
                        "#10" or "#xa" or "#xA" => '\n',
                        "#13" or "#xd" or "#xD" => '\r',
                        "#9" or "#x9" => '\t',
                        _ => null
                    };
                    if (character == null) return null;
                    text.Append(raw, copied, index - copied).Append(character.Value);
                    copied = end + 1;
                }
                return text.Append(raw, copied, raw.Length - copied).ToString();
            }

            private bool Skip(ReadOnlySpan<byte> token) {
                if (!_xml.Slice(_position).StartsWith(token)) return false;
                _position += token.Length;
                return true;
            }

            internal static bool Matches(ReadOnlySpan<byte> xml, int position, string token) {
                if (xml.Length - position < token.Length) return false;
                for (int index = 0; index < token.Length; index++) {
                    if (xml[position + index] != token[index]) return false;
                }
                return true;
            }

            private static bool Is(ReadOnlySpan<byte> name, ReadOnlySpan<byte> expected) => name.SequenceEqual(expected);

            /// <summary>Returns the listed spelling of <paramref name="value"/>, so each cell does not allocate its own copy.</summary>
            private static string? Known(ReadOnlySpan<byte> value, string[] expected) {
                foreach (string candidate in expected) {
                    if (value.Length == candidate.Length && Matches(value, 0, candidate)) return candidate;
                }
                return null;
            }

            /// <summary>Rows usually repeat one span, so the previous row's text is reused when the bytes match.</summary>
            private string Spans(ReadOnlySpan<byte> value) {
                if (_spans != null && value.Length == _spans.Length && Matches(value, 0, _spans)) return _spans;
                return _spans = Text(value);
            }

            /// <summary>
            /// Short canonical integers, the bulk of style indexes and shared-string values, come from one shared table.
            /// Anything else, including a leading zero that must be kept verbatim, gets its own string.
            /// </summary>
            private static string Number(ReadOnlySpan<byte> ascii) {
                if (ascii.Length == 0 || ascii.Length > 4 || (ascii[0] == (byte)'0' && ascii.Length > 1)) return Text(ascii);
                int number = 0;
                foreach (byte digit in ascii) {
                    if (digit < (byte)'0' || digit > (byte)'9') return Text(ascii);
                    number = number * 10 + digit - '0';
                }
                return SmallNumbers[number] ??= Text(ascii);
            }

            private static string Text(ReadOnlySpan<byte> ascii) {
    #if NET5_0_OR_GREATER
                return Encoding.ASCII.GetString(ascii);
    #else
                var characters = new char[ascii.Length];
                for (int index = 0; index < characters.Length; index++) characters[index] = (char)ascii[index];
                return new string(characters);
    #endif
            }
        }
    }
}
