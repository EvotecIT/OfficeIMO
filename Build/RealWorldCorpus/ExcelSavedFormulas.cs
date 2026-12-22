using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.RealWorldCorpus;

internal sealed record ExcelSavedFormula(string Sheet, int Row, int Column, ExcelFormulaValue Value, bool IsArray, bool IsDataTable, bool HasRichValue) {
    /// <summary>Why the stored formula tokens cannot be recalculated from the file alone, for a formula whose text no engine gave.</summary>
    internal string? NotTestableTokens { get; init; }
    /// <summary>For a data table, the cells around it that hold its formulas and input values.</summary>
    internal ExcelCellArea[] DataTableReads { get; init; } = Array.Empty<ExcelCellArea>();
}

/// <summary>A cell filled by the array formula or data table in the owner cell of the same sheet.</summary>
internal sealed record ExcelSavedMember(string Sheet, int Row, int Column, int OwnerRow, int OwnerColumn);

/// <summary>The formula cells of one workbook with the results its file stores, and what the file says about who calculated them.</summary>
internal sealed class ExcelSavedWorkbook {
    internal string Format { get; set; } = string.Empty;
    internal List<ExcelSavedFormula> Formulas { get; } = new();
    /// <summary>Cells filled by a multi-cell array formula or data table other than its first cell. They are cleared but not compared.</summary>
    internal List<ExcelSavedMember> Members { get; } = new();
    /// <summary>Every cell whose saved value is a calculated result: what each engine must forget before it calculates.</summary>
    internal IEnumerable<(string Sheet, int Row, int Column)> ResultCells => Formulas.Select(formula => (formula.Sheet, formula.Row, formula.Column))
        .Concat(Members.Select(member => (member.Sheet, member.Row, member.Column)));
    /// <summary>Why the saved results cannot be taken as Excel's current ones; null when they can.</summary>
    internal string? NotTestableReason { get; set; }
    internal bool Iterates { get; set; }
    internal bool PrecisionAsDisplayed { get; set; }
}

/// <summary>
/// Reads saved formula results straight from the file: worksheet XML or BIFF records. It does not use the Excel engine, so
/// what the engine is compared with does not depend on how the engine loads a file.
/// </summary>
internal static class ExcelSavedFormulas {
    internal const string NotExcel = "not-calculated-by-excel";
    internal const string ProducerNotRecorded = "producer-not-recorded";
    internal const string Biff5 = "xls-biff5";
    internal const string RecalculationPending = "recalculation-pending";
    internal const string ManualCalculation = "manual-calculation-not-saved-current";

    internal static ExcelSavedWorkbook? Read(byte[] content) {
        if (content.AsSpan().StartsWith("PK"u8)) return ReadOpenXml(content);
        return OfficeCompoundFileReader.TryRead(content, out OfficeCompoundFile? compound, out _) && compound != null ? ReadBiff(compound) : null;
    }

    private static ExcelSavedWorkbook? ReadOpenXml(byte[] content) {
        using var archive = new ZipArchive(new MemoryStream(content, writable: false), ZipArchiveMode.Read);
        var entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        foreach (ZipArchiveEntry entry in archive.Entries) entries.TryAdd(entry.FullName.Replace('\\', '/').TrimStart('/'), entry);
        string? workbookPart = ReadRelationships(entries, string.Empty).Values.FirstOrDefault(item => item.Type.EndsWith("/officeDocument", StringComparison.Ordinal)).Target;
        if (workbookPart == null || !entries.TryGetValue(workbookPart, out ZipArchiveEntry? workbookEntry)) return null;
        // Binary workbooks have the same package but BIFF12 parts, which this reader does not cover.
        if (!workbookPart.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) return null;

        var workbook = new ExcelSavedWorkbook { Format = "xlsx" };
        var sheets = new List<(string Name, string Id)>();
        bool savedByExcel = false, hasCalculationId = false, pending = false, manual = false, calculateOnSave = true, completed = true;
        using (XmlReader xml = Open(workbookEntry)) {
            while (xml.Read()) {
                if (xml.NodeType != XmlNodeType.Element) continue;
                switch (xml.LocalName) {
                    case "fileVersion": savedByExcel = xml.GetAttribute("appName") == "xl"; break;
                    case "sheet" when xml.Depth == 2: sheets.Add((xml.GetAttribute("name") ?? string.Empty, RelationshipId(xml) ?? string.Empty)); break;
                    case "calcPr":
                        hasCalculationId = xml.GetAttribute("calcId") is { Length: > 0 } id && id != "0";
                        pending = Flag(xml.GetAttribute("fullCalcOnLoad"), false);
                        manual = xml.GetAttribute("calcMode") == "manual";
                        calculateOnSave = Flag(xml.GetAttribute("calcOnSave"), true);
                        completed = Flag(xml.GetAttribute("calcCompleted"), true);
                        workbook.Iterates = Flag(xml.GetAttribute("iterate"), false);
                        workbook.PrecisionAsDisplayed = !Flag(xml.GetAttribute("fullPrecision"), true);
                        break;
                }
            }
        }
        string? application = ReadApplication(entries);
        workbook.NotTestableReason = string.IsNullOrWhiteSpace(application) ? ProducerNotRecorded
            : !(savedByExcel && hasCalculationId && IsExcel(application)) ? NotExcel
            : pending || !completed ? RecalculationPending
            : manual && !calculateOnSave ? ManualCalculation
            : null;

        Dictionary<string, (string Type, string Target)> relationships = ReadRelationships(entries, workbookPart);
        foreach ((string name, string id) in sheets) {
            if (!relationships.TryGetValue(id, out (string Type, string Target) relationship)
                || !relationship.Type.EndsWith("/worksheet", StringComparison.Ordinal)
                || !entries.TryGetValue(relationship.Target, out ZipArchiveEntry? sheet)) continue;
            ReadWorksheet(workbook, name, sheet);
        }
        return workbook;
    }

    private static void ReadWorksheet(ExcelSavedWorkbook workbook, string sheet, ZipArchiveEntry entry) {
        using XmlReader xml = Open(entry);
        var areas = new List<(ExcelCellArea Area, int Row, int Column)>();
        var plainCells = new List<(int Row, int Column)>();
        int row = 0, column = 0;
        while (xml.Read()) {
            if (xml.NodeType != XmlNodeType.Element) continue;
            if (xml.LocalName == "row" && xml.Depth == 2) {
                row = int.TryParse(xml.GetAttribute("r"), NumberStyles.None, CultureInfo.InvariantCulture, out int number) ? number : row + 1;
                column = 0;
            } else if (xml.LocalName == "c" && xml.Depth == 3) {
                if (xml.GetAttribute("r") is { } reference && ExcelCellArea.TryParse(reference, out ExcelCellArea cell)) {
                    row = cell.Top;
                    column = cell.Left;
                } else {
                    column++;
                }
                ReadCell(workbook, sheet, xml, row, column, areas, plainCells);
            }
        }
        if (areas.Count == 0) return;
        int[] owners = FindAreas(plainCells, areas.ConvertAll(item => item.Area));
        for (int index = 0; index < owners.Length; index++) {
            if (owners[index] >= 0) workbook.Members.Add(new ExcelSavedMember(sheet, plainCells[index].Row, plainCells[index].Column, areas[owners[index]].Row, areas[owners[index]].Column));
        }
    }

    // The area each cell is in, or -1. Goes down the rows once and keeps the last area that began in each column, because the
    // arrays and data tables of a sheet never overlap.
    private static int[] FindAreas(List<(int Row, int Column)> cells, List<ExcelCellArea> areas) {
        int[] found = new int[cells.Count], owners = new int[ExcelCellArea.MaxColumn + 1];
        Array.Fill(found, -1);
        Array.Fill(owners, -1);
        int[] starts = Enumerable.Range(0, areas.Count).OrderBy(index => areas[index].Top).ToArray();
        int next = 0;
        foreach (int cell in Enumerable.Range(0, cells.Count).OrderBy(index => cells[index].Row)) {
            (int row, int column) = cells[cell];
            for (; next < starts.Length && areas[starts[next]].Top <= row; next++) {
                ExcelCellArea area = areas[starts[next]];
                Array.Fill(owners, starts[next], area.Left, area.Right - area.Left + 1);
            }
            if (column < owners.Length && owners[column] >= 0 && areas[owners[column]].Contains(row, column)) found[cell] = owners[column];
        }
        return found;
    }

    private static void ReadCell(ExcelSavedWorkbook workbook, string sheet, XmlReader xml, int row, int column, List<(ExcelCellArea, int, int)> areas, List<(int, int)> plainCells) {
        string? type = xml.GetAttribute("t");
        bool richValue = xml.GetAttribute("vm") != null;
        bool formula = false, array = false, dataTable = false;
        string? value = null;
        ExcelCellArea[] tableReads = Array.Empty<ExcelCellArea>();
        if (!xml.IsEmptyElement) {
            int depth = xml.Depth;
            bool advance = true;
            while ((!advance || xml.Read()) && xml.Depth > depth) {
                advance = true;
                if (xml.NodeType != XmlNodeType.Element || xml.Depth != depth + 1) continue;
                if (xml.LocalName == "f") {
                    string? kind = xml.GetAttribute("t");
                    array = kind == "array";
                    dataTable = kind == "dataTable";
                    if ((array || dataTable) && xml.GetAttribute("ref") is { } range && ExcelCellArea.TryParse(range, out ExcelCellArea area)) {
                        if (!area.IsSingleCell) areas.Add((area, row, column));
                        if (dataTable) tableReads = AroundDataTable(area, Flag(xml.GetAttribute("dt2D"), false));
                    }
                    // Excel leaves an empty formula in some cells an array fills; only the array's first cell has one of its own.
                    formula = xml.ReadElementContentAsString().Length > 0 || dataTable || kind == "shared";
                    advance = false;
                } else if (xml.LocalName == "v") {
                    value = xml.ReadElementContentAsString();
                    advance = false;
                }
            }
        }
        if (!formula) {
            if (value != null) plainCells.Add((row, column));
            return;
        }
        workbook.Formulas.Add(new ExcelSavedFormula(sheet, row, column, ParseValue(type, value), array, dataTable, richValue) { DataTableReads = tableReads });
    }

    // A data table with one input has its formulas on one side and its input values on the other. With two inputs both sides
    // hold values, and the one formula is in the corner.
    private static ExcelCellArea[] AroundDataTable(ExcelCellArea table, bool twoInputs) {
        if (table.Top == 1 || table.Left == 1) return Array.Empty<ExcelCellArea>();
        var above = new ExcelCellArea(table.Top - 1, twoInputs ? table.Left - 1 : table.Left, table.Top - 1, table.Right);
        return new[] { above, new ExcelCellArea(table.Top, table.Left - 1, table.Bottom, table.Left - 1) };
    }

    private static ExcelFormulaValue ParseValue(string? type, string? value) {
        if (value == null) return ExcelFormulaValue.None;
        return type switch {
            "str" => ExcelFormulaValue.FromText(DecodeEscapes(value)),
            "b" => ExcelFormulaValue.FromBoolean(value is "1" or "true"),
            "e" => ExcelFormulaValue.FromError(value),
            null or "n" when double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) => ExcelFormulaValue.FromNumber(number),
            _ => ExcelFormulaValue.None
        };
    }

    // SpreadsheetML writes characters XML cannot carry as _xHHHH_.
    private static string DecodeEscapes(string value) {
        int start = value.IndexOf("_x", StringComparison.Ordinal);
        if (start < 0) return value;
        var text = new StringBuilder(value.Length);
        for (int index = 0; index < value.Length; index++) {
            if (value[index] == '_' && index + 6 < value.Length && value[index + 1] == 'x' && value[index + 6] == '_'
                && ushort.TryParse(value.AsSpan(index + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ushort code)) {
                text.Append((char)code);
                index += 6;
            } else {
                text.Append(value[index]);
            }
        }
        return text.ToString();
    }

    private static string? ReadApplication(Dictionary<string, ZipArchiveEntry> entries) {
        string? part = ReadRelationships(entries, string.Empty).Values.FirstOrDefault(item => item.Type.EndsWith("/extended-properties", StringComparison.Ordinal)
            || item.Type.EndsWith("/extendedProperties", StringComparison.Ordinal)).Target;
        if (part == null || !entries.TryGetValue(part, out ZipArchiveEntry? entry)) return null;
        using XmlReader xml = Open(entry);
        while (xml.Read()) {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "Application") return xml.ReadElementContentAsString();
        }
        return null;
    }

    private static bool IsExcel(string application) => application.StartsWith("Microsoft", StringComparison.OrdinalIgnoreCase) && application.Contains("Excel", StringComparison.OrdinalIgnoreCase);

    private static Dictionary<string, (string Type, string Target)> ReadRelationships(Dictionary<string, ZipArchiveEntry> entries, string part) {
        var relationships = new Dictionary<string, (string, string)>(StringComparer.Ordinal);
        int slash = part.LastIndexOf('/');
        string folder = part[..(slash + 1)];
        if (!entries.TryGetValue(folder + "_rels/" + part[(slash + 1)..] + ".rels", out ZipArchiveEntry? entry)) return relationships;
        using XmlReader xml = Open(entry);
        while (xml.Read()) {
            if (xml.NodeType != XmlNodeType.Element || xml.LocalName != "Relationship" || xml.GetAttribute("TargetMode") == "External") continue;
            if (xml.GetAttribute("Id") is not { } id || xml.GetAttribute("Target") is not { } target) continue;
            if (!Uri.TryCreate(new Uri("http://package/" + folder), target.Replace('\\', '/'), out Uri? resolved)) continue;
            relationships[id] = (xml.GetAttribute("Type") ?? string.Empty, Uri.UnescapeDataString(resolved.AbsolutePath).TrimStart('/'));
        }
        return relationships;
    }

    private static string? RelationshipId(XmlReader xml) {
        for (int index = 0; index < xml.AttributeCount; index++) {
            xml.MoveToAttribute(index);
            if (xml.LocalName != "id" || !xml.NamespaceURI.EndsWith("/relationships", StringComparison.Ordinal)) continue;
            string id = xml.Value;
            xml.MoveToElement();
            return id;
        }
        xml.MoveToElement();
        return null;
    }

    private static bool Flag(string? value, bool fallback) => value == null ? fallback : value is "1" or "true" or "on";

    private static XmlReader Open(ZipArchiveEntry entry) => XmlReader.Create(entry.Open(), new XmlReaderSettings {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CloseInput = true
    });

    private const int Bof = 0x0809, Eof = 0x000A, BoundSheet = 0x0085, FilePass = 0x002F, CodePage = 0x0042, CalcMode = 0x000D,
        SaveRecalc = 0x005F, Uncalced = 0x005E, Iteration = 0x0011, Precision = 0x000E, Formula = 0x0006, StringResult = 0x0207,
        ArrayBiff8 = 0x0221, SharedFormula = 0x04BC, TableBiff8 = 0x0236, Continue = 0x003C, ExternSheet = 0x0017, SupBook = 0x01AE;

    private static ExcelSavedWorkbook? ReadBiff(OfficeCompoundFile compound) {
        byte[]? stream = compound.Streams.FirstOrDefault(item => item.Key.Equals("Workbook", StringComparison.OrdinalIgnoreCase)).Value
            ?? compound.Streams.FirstOrDefault(item => item.Key.Equals("Book", StringComparison.OrdinalIgnoreCase)).Value;
        if (stream == null) return null;
        var workbook = new ExcelSavedWorkbook { Format = "xls" };
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        Encoding ansi = Encoding.GetEncoding(1252);
        bool biff8 = false, manual = false, calculateOnSave = true, uncalculated = false;
        var sheets = new List<(string Name, int Offset)>();
        var books = new List<string?>();
        var links = new List<string?>();
        foreach (BiffRecord record in Records(stream, 0)) {
            ReadOnlySpan<byte> data = stream.AsSpan(record.Offset, record.Length);
            switch (record.Type) {
                case Bof when data.Length >= 2: biff8 = BinaryPrimitives.ReadUInt16LittleEndian(data) >= 0x0600; break;
                case FilePass: throw new ExcelSavedFormulasProtectedException();
                case CodePage when data.Length >= 2: ansi = AnsiEncoding(BinaryPrimitives.ReadUInt16LittleEndian(data)); break;
                case Precision when data.Length >= 2: workbook.PrecisionAsDisplayed = data[0] == 0; break;
                case SupBook when data.Length >= 4: books.Add(DescribeBook(data)); break;
                case ExternSheet when biff8 && data.Length >= 2:
                    for (int entry = 2; entry + 6 <= data.Length; entry += 6) links.Add(books.ElementAtOrDefault(BinaryPrimitives.ReadUInt16LittleEndian(data[entry..])));
                    break;
                case BoundSheet when data.Length >= 8 && data[5] == 0:
                    sheets.Add((biff8 ? ReadBiff8Characters(data[7..], data[6]) : ansi.GetString(data.Slice(7, Math.Min(data[6], data.Length - 7))),
                        BinaryPrimitives.ReadInt32LittleEndian(data)));
                    break;
            }
        }
        foreach ((string name, int offset) in sheets) {
            if (offset < 0 || offset >= stream.Length) continue;
            ReadBiffWorksheet(workbook, stream, name, offset, biff8, ansi, links, ref manual, ref calculateOnSave, ref uncalculated);
        }
        if (!biff8) workbook.Format = Biff5;
        string? application = ReadApplication(compound);
        workbook.NotTestableReason = string.IsNullOrWhiteSpace(application) ? ProducerNotRecorded
            : !IsExcel(application) ? NotExcel
            : uncalculated ? RecalculationPending
            : manual && !calculateOnSave ? ManualCalculation
            : null;
        return workbook;
    }

    private static void ReadBiffWorksheet(ExcelSavedWorkbook workbook, byte[] stream, string sheet, int offset, bool biff8, Encoding ansi, List<string?> links,
        ref bool manual, ref bool calculateOnSave, ref bool uncalculated) {
        List<BiffRecord> records = Records(stream, offset).ToList();
        var areas = new List<(ExcelCellArea Area, bool DataTable, bool TwoInputs)>();
        foreach (BiffRecord record in records) {
            ReadOnlySpan<byte> data = stream.AsSpan(record.Offset, record.Length);
            switch (record.Type) {
                case Uncalced: uncalculated = true; break;
                case CalcMode when data.Length >= 2: manual = BinaryPrimitives.ReadInt16LittleEndian(data) == 0; break;
                case SaveRecalc when data.Length >= 2: calculateOnSave = data[0] != 0; break;
                case Iteration when data.Length >= 2: workbook.Iterates |= data[0] != 0; break;
                case ArrayBiff8 or TableBiff8 when data.Length >= 8:
                    areas.Add((new ExcelCellArea(BinaryPrimitives.ReadUInt16LittleEndian(data) + 1, data[4] + 1,
                        BinaryPrimitives.ReadUInt16LittleEndian(data[2..]) + 1, data[5] + 1), record.Type == TableBiff8, record.Type == TableBiff8 && (data[6] & 0x08) != 0));
                    break;
            }
        }
        var sharedReasons = new Dictionary<uint, string?>();
        int[] formulas = Enumerable.Range(0, records.Count).Where(index => records[index].Type == Formula && records[index].Length >= 20).ToArray();
        int[] owners = areas.Count == 0 ? Array.Empty<int>() : FindAreas(formulas.Select(index => (BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(records[index].Offset)) + 1,
            BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(records[index].Offset + 2)) + 1)).ToList(), areas.ConvertAll(item => item.Area));
        for (int formula = 0; formula < formulas.Length; formula++) {
            int index = formulas[formula];
            ReadOnlySpan<byte> data = stream.AsSpan(records[index].Offset, records[index].Length);
            int row = BinaryPrimitives.ReadUInt16LittleEndian(data) + 1, column = BinaryPrimitives.ReadUInt16LittleEndian(data[2..]) + 1;
            bool array = false, dataTable = false;
            ExcelSavedMember? member = null;
            ExcelCellArea[] tableReads = Array.Empty<ExcelCellArea>();
            if (owners.Length > 0 && owners[formula] >= 0) {
                (ExcelCellArea area, bool isTable, bool twoInputs) = areas[owners[formula]];
                array = !isTable;
                dataTable = isTable;
                if (isTable) tableReads = AroundDataTable(area, twoInputs);
                if (area.Top != row || area.Left != column) member = new ExcelSavedMember(sheet, row, column, area.Top, area.Left);
            }
            if (member != null) workbook.Members.Add(member);
            else workbook.Formulas.Add(new ExcelSavedFormula(sheet, row, column, ReadBiffResult(stream, records, index, data.Slice(6, 8), biff8, ansi), array, dataTable, false) {
                NotTestableTokens = biff8 ? TokenReason(stream, records, index, data[20..], links, sharedReasons) : null,
                DataTableReads = tableReads
            });
        }
    }

    // A shared formula follows its first cell, and every member names that cell.
    private static string? TokenReason(byte[] stream, List<BiffRecord> records, int index, ReadOnlySpan<byte> tokens, List<string?> links, Dictionary<uint, string?> sharedReasons) {
        const int sharedMember = 0x01;
        if (tokens.Length < 7 || tokens[2] != sharedMember) return ScanTokens(tokens, links);
        uint group = BinaryPrimitives.ReadUInt32LittleEndian(tokens[3..]);
        if (index + 1 < records.Count) {
            ReadOnlySpan<byte> owner = stream.AsSpan(records[index + 1].Offset, records[index + 1].Length);
            if (records[index + 1].Type == SharedFormula && owner.Length > 8) sharedReasons[group] = ScanTokens(owner[8..], links);
            else if (records[index + 1].Type == ArrayBiff8 && owner.Length > 12) return ScanTokens(owner[12..], links);
        }
        return sharedReasons.GetValueOrDefault(group);
    }

    // Walks BIFF8 formula tokens only far enough to find clock, chance and machine functions and links to other books.
    private static string? ScanTokens(ReadOnlySpan<byte> formula, List<string?> links) {
        if (formula.Length < 2) return null;
        ReadOnlySpan<byte> tokens = formula.Slice(2, Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(formula), formula.Length - 2));
        for (int at = 0; at < tokens.Length;) {
            int token = tokens[at++];
            if (token >= 0x40) token = (token & 0x1F) | 0x20;
            ReadOnlySpan<byte> operand = tokens[at..];
            int size = token switch {
                0x01 or 0x02 or 0x23 or 0x24 or 0x2A or 0x2C => 4,
                >= 0x03 and <= 0x16 => 0,
                0x17 when operand.Length >= 2 => 2 + operand[0] * ((operand[1] & 1) + 1),
                0x19 when operand.Length >= 3 => 3 + ((operand[0] & 4) != 0 ? (BinaryPrimitives.ReadUInt16LittleEndian(operand[1..]) + 1) * 2 : 0),
                0x1C or 0x1D => 1,
                0x1E or 0x21 or 0x29 => 2,
                0x1F or 0x25 or 0x2B or 0x2D => 8,
                0x20 => 7,
                0x22 => 3,
                0x26 or 0x27 or 0x28 or 0x39 or 0x3A or 0x3C => 6,
                0x3B or 0x3D => 10,
                _ => -1
            };
            if (size < 0 || size > operand.Length) return null;
            const int rand = 63, now = 74, cell = 125, today = 221, info = 244;
            if (token is 0x21 or 0x22 && (BinaryPrimitives.ReadUInt16LittleEndian(operand[(token - 0x21)..]) & 0x7FFF) is rand or now or cell or today or info) return ExcelFormulaAnalysis.VolatileFunction;
            if (token is 0x39 or 0x3A or 0x3B && links.ElementAtOrDefault(BinaryPrimitives.ReadUInt16LittleEndian(operand)) is { } reason) return reason;
            at += size;
        }
        return null;
    }

    private static string? DescribeBook(ReadOnlySpan<byte> supBook) => BinaryPrimitives.ReadUInt16LittleEndian(supBook[2..]) switch {
        0x0401 => null,
        0x3A01 => ExcelFormulaAnalysis.UserFunction,
        _ => ExcelFormulaAnalysis.ExternalWorkbook
    };

    private static ExcelFormulaValue ReadBiffResult(byte[] stream, List<BiffRecord> records, int index, ReadOnlySpan<byte> result, bool biff8, Encoding ansi) {
        if (result[6] != 0xFF || result[7] != 0xFF) return ExcelFormulaValue.FromNumber(BinaryPrimitives.ReadDoubleLittleEndian(result));
        switch (result[0]) {
            case 1: return ExcelFormulaValue.FromBoolean(result[2] != 0);
            case 2: return ErrorText(result[2]) is { } error ? ExcelFormulaValue.FromError(error) : ExcelFormulaValue.None;
            case 3: return ExcelFormulaValue.FromText(string.Empty);
            case not 0: return ExcelFormulaValue.None;
        }
        // The text follows in a STRING record, after the shared, array or table definition the formula may own.
        for (int next = index + 1; next < records.Count && next <= index + 3; next++) {
            if (records[next].Type == Formula) break;
            if (records[next].Type != StringResult) continue;
            var bytes = new List<byte[]> { stream.AsSpan(records[next].Offset, records[next].Length).ToArray() };
            for (int part = next + 1; part < records.Count && records[part].Type == Continue; part++) bytes.Add(stream.AsSpan(records[part].Offset, records[part].Length).ToArray());
            return ReadStringRecord(bytes, biff8, ansi);
        }
        return ExcelFormulaValue.None;
    }

    private static ExcelFormulaValue ReadStringRecord(List<byte[]> parts, bool biff8, Encoding ansi) {
        if (parts[0].Length < 2) return ExcelFormulaValue.None;
        int length = BinaryPrimitives.ReadUInt16LittleEndian(parts[0]);
        if (length == 0) return ExcelFormulaValue.FromText(string.Empty);
        if (!biff8) {
            byte[] all = parts.SelectMany((part, index) => index == 0 ? part.Skip(2) : part).Take(length).ToArray();
            return all.Length == length ? ExcelFormulaValue.FromText(ansi.GetString(all)) : ExcelFormulaValue.None;
        }
        var text = new StringBuilder(length);
        for (int part = 0; part < parts.Count && text.Length < length; part++) {
            // Each CONTINUE record restarts with a flag byte that says whether its characters are 8-bit.
            ReadOnlySpan<byte> data = parts[part].AsSpan(part == 0 ? 2 : 0);
            if (data.IsEmpty) continue;
            text.Append(ReadBiff8Characters(data, length - text.Length));
        }
        return text.Length == length ? ExcelFormulaValue.FromText(text.ToString()) : ExcelFormulaValue.None;
    }

    private static string ReadBiff8Characters(ReadOnlySpan<byte> data, int count) {
        bool wide = (data[0] & 1) != 0;
        data = data[1..];
        return wide
            ? Encoding.Unicode.GetString(data[..(Math.Min(count, data.Length / 2) * 2)])
            : Encoding.Latin1.GetString(data[..Math.Min(count, data.Length)]);
    }

    private static string? ReadApplication(OfficeCompoundFile compound) {
        byte[]? summary = compound.Streams.FirstOrDefault(item => item.Key.Equals("\u0005SummaryInformation", StringComparison.OrdinalIgnoreCase)).Value;
        if (summary == null) return null;
        try {
            const uint applicationName = 18;
            return OfficeOlePropertySetReader.ReadSections(summary)
                .Select(section => section.Properties.TryGetValue(applicationName, out OfficeOlePropertyValue? value) ? value.AsString() : null)
                .FirstOrDefault(name => name != null);
        } catch (Exception exception) when (exception is IOException or ArgumentException or InvalidDataException or OverflowException) {
            return null;
        }
    }

    private static Encoding AnsiEncoding(ushort codePage) {
        try {
            return Encoding.GetEncoding(codePage switch { 0x8000 => 10000, 0x8001 => 1252, _ => codePage });
        } catch (Exception exception) when (exception is ArgumentException or NotSupportedException) {
            return Encoding.GetEncoding(1252);
        }
    }

    private static string? ErrorText(byte code) => code switch {
        0x00 => "#NULL!", 0x07 => "#DIV/0!", 0x0F => "#VALUE!", 0x17 => "#REF!", 0x1D => "#NAME?", 0x24 => "#NUM!", 0x2A => "#N/A", _ => null
    };

    private readonly record struct BiffRecord(int Type, int Offset, int Length);

    // One substream, without the chart substreams embedded in it.
    private static IEnumerable<BiffRecord> Records(byte[] stream, int offset) {
        int depth = 0;
        while (offset + 4 <= stream.Length) {
            int type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(offset)), length = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(offset + 2));
            offset += 4;
            if (length > stream.Length - offset) yield break;
            if (type == Bof) depth++;
            if (depth <= 1) yield return new BiffRecord(type, offset, length);
            if (type == Eof && --depth <= 0) yield break;
            offset += length;
        }
    }
}

internal sealed class ExcelSavedFormulasProtectedException : IOException {
    internal ExcelSavedFormulasProtectedException() : base("The workbook is encrypted; its saved formula results cannot be read.") { }
}

/// <summary>A rectangle of cells with one-based, inclusive bounds.</summary>
internal readonly record struct ExcelCellArea(int Top, int Left, int Bottom, int Right) {
    internal const int MaxRow = 1_048_576, MaxColumn = 16_384;

    internal bool IsSingleCell => Top == Bottom && Left == Right;
    internal bool Contains(int row, int column) => row >= Top && row <= Bottom && column >= Left && column <= Right;

    /// <summary>Parses A1, A1:B2, A:B and 1:2, with or without dollar signs.</summary>
    internal static bool TryParse(string text, out ExcelCellArea area) {
        area = default;
        int colon = text.IndexOf(':');
        ReadOnlySpan<char> first = colon < 0 ? text : text.AsSpan(0, colon), second = colon < 0 ? first : text.AsSpan(colon + 1);
        if (!TryParseCorner(first, out int row1, out int column1) || !TryParseCorner(second, out int row2, out int column2)) return false;
        if (row1 == 0 != (row2 == 0) || column1 == 0 != (column2 == 0) || colon < 0 && (row1 == 0 || column1 == 0)) return false;
        area = new ExcelCellArea(row1 == 0 ? 1 : Math.Min(row1, row2), column1 == 0 ? 1 : Math.Min(column1, column2),
            row1 == 0 ? MaxRow : Math.Max(row1, row2), column1 == 0 ? MaxColumn : Math.Max(column1, column2));
        return true;
    }

    private static bool TryParseCorner(ReadOnlySpan<char> text, out int row, out int column) {
        row = column = 0;
        int index = 0;
        if (index < text.Length && text[index] == '$') index++;
        while (index < text.Length && char.IsAsciiLetter(text[index]) && column <= MaxColumn) column = column * 26 + (char.ToUpperInvariant(text[index++]) - 'A' + 1);
        if (index < text.Length && text[index] == '$') index++;
        while (index < text.Length && char.IsAsciiDigit(text[index]) && row <= MaxRow) row = row * 10 + (text[index++] - '0');
        return index == text.Length && (row > 0 || column > 0) && row <= MaxRow && column <= MaxColumn;
    }
}
