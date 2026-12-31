using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Excel;

namespace OfficeIMO.Reader.Excel;

internal static partial class ExcelReaderAdapter {
    /// <summary>
    /// Reads the words a worksheet shows outside its cells: notes and comment threads, shapes, charts, headers and
    /// footers. A selected range keeps only the notes and shapes that belong to its cells.
    /// </summary>
    private static List<(string Label, string Text)> ReadTextOutsideCells(ExcelSheet sheet, string? a1Range, List<string> warnings) {
        int startRow = 0, startColumn = 0, endRow = 0, endColumn = 0;
        bool selected = !string.IsNullOrWhiteSpace(a1Range)
            && ExcelA1.TryParseRange(a1Range!, out startRow, out startColumn, out endRow, out endColumn);
        bool Includes(int row, int column) => !selected
            || row >= startRow && row <= endRow && column >= startColumn && column <= endColumn;

        var lines = new List<(string Label, string Text)>();
        void Add(string label, string? text) {
            if (!string.IsNullOrWhiteSpace(text)) lines.Add((label, text!.Trim()));
        }

        foreach (ExcelCommentInfo note in sheet.GetDisplayedComments()) {
            if (Includes(note.Row, note.Column))
                Add("Note " + note.CellReference + (string.IsNullOrWhiteSpace(note.Author) ? string.Empty : " (" + note.Author + ")"), note.Text);
        }
        foreach ((string? cell, _, string text) in sheet.GetShapeTexts()) {
            if (cell == null ? !selected : ExcelA1.ParseCellRef(cell) is var (row, column) && Includes(row, column)) Add("Shape", text);
        }
        if (selected) return lines;
        foreach (ExcelChart chart in sheet.ClassicCharts) {
            try {
                Add("Chart", string.Join("; ", new[] { chart.Title }.Concat(chart.GetAxisAndTrendlineWords()).Concat(chart.GetWordsStoredInChart()).Concat(chart.GetUndrawnWords())
                    .Where(static word => !string.IsNullOrWhiteSpace(word)).Distinct(StringComparer.Ordinal)));
            } catch (Exception exception) when (exception is InvalidDataException or XmlException) {
                warnings.Add("Chart '" + chart.Name + "' on worksheet '" + sheet.Name + "' was not read, because its part is missing or damaged.");
            }
        }
        foreach ((bool footer, string text) in sheet.GetHeaderFooterTexts()) Add(footer ? "Footer" : "Header", text);
        return lines;
    }

    /// <summary>Emits those words after the sheet's rows, in chunks that respect the caller's size.</summary>
    private static IEnumerable<ReaderChunk> ExtractTextOutsideCells(ExcelSheet sheet, string sourceName, ReaderOptions readerOptions,
        string? a1Range, IReadOnlyList<string>? sheetWarnings, IReadOnlyList<string>? documentWarnings, CancellationToken cancellationToken) {
        var damaged = new List<string>();
        List<(string Label, string Text)> lines = ReadTextOutsideCells(sheet, a1Range, damaged);
        return ChunkLines(lines, "text", sheet.Name, sourceName, readerOptions, Combine(sheetWarnings, damaged), documentWarnings, cancellationToken);
    }

    /// <summary>Reads what the chart on a chart sheet says, or says that it was not read.</summary>
    private static IEnumerable<ReaderChunk> ExtractChartSheet(ExcelChartSheet sheet, string sourceName, ReaderOptions readerOptions,
        IReadOnlyList<string>? documentWarnings, CancellationToken cancellationToken) {
        IReadOnlyList<(string Label, string Text)>? lines = null;
        try {
            lines = sheet.Chart?.GetChartSheetWords();
        } catch (Exception exception) when (exception is InvalidDataException or XmlException) {
            // The warning below covers it.
        }
        IReadOnlyList<string>? warnings = lines is { Count: > 0 } ? null : new[] { "Chart sheet '" + sheet.Name + "' was not read." };
        return ChunkLines(lines ?? Array.Empty<(string, string)>(), "chart", sheet.Name, sourceName, readerOptions, warnings, documentWarnings, cancellationToken);
    }

    /// <summary>Emits labelled lines in chunks that respect the caller's size, and at least one chunk when there is a warning.</summary>
    private static IEnumerable<ReaderChunk> ChunkLines(IReadOnlyList<(string Label, string Text)> lines, string source, string sheetName, string sourceName,
        ReaderOptions readerOptions, IReadOnlyList<string>? sheetWarnings, IReadOnlyList<string>? documentWarnings, CancellationToken cancellationToken) {
        int maximum = readerOptions.MaxChars > 0 ? readerOptions.MaxChars : int.MaxValue;
        bool writeMarkdown = readerOptions.Projection == ReaderProjection.Full;
        var text = new StringBuilder();
        var markdown = new StringBuilder();
        int index = 0;

        ReaderChunk Flush() {
            var chunk = new ReaderChunk {
                Id = "excel-" + Path.GetFileName(sourceName) + "-" + sheetName + "-" + source + "-" + index.ToString("D4", CultureInfo.InvariantCulture),
                Kind = ReaderInputKind.Excel,
                Location = new ReaderLocation {
                    Path = sourceName, Sheet = sheetName, SourceBlockIndex = index, SourceBlockKind = "sheet-" + source
                },
                Text = text.ToString(),
                Markdown = writeMarkdown ? markdown.ToString() : null,
                Warnings = index == 0 ? Combine(documentWarnings, sheetWarnings) : null
            };
            index++;
            text.Clear();
            markdown.Clear();
            return chunk;
        }

        foreach ((string label, string value) in lines) {
            cancellationToken.ThrowIfCancellationRequested();
            // Every part of a long note repeats its label, so an overlong author must not fill the chunks.
            int labelLimit = Math.Max(16, Math.Min(maximum / 4, 200));
            if (char.IsHighSurrogate(label[Math.Min(label.Length, labelLimit) - 1])) labelLimit--;
            string prefix = (label.Length > labelLimit ? label.Substring(0, labelLimit) : label) + ": ";
            int prefixLength = writeMarkdown ? EscapeMarkdown(prefix).Length : prefix.Length;
            for (int start = 0; start < value.Length;) {
                // Escaping can lengthen the Markdown, so the longer of the two decides what still fits.
                int used = Math.Max(text.Length, markdown.Length) + prefixLength + 4;
                int length = Math.Min(value.Length - start, Math.Max(0, maximum - used));
                while (length > 1 && writeMarkdown && used + EscapeMarkdown(value.Substring(start, length)).Length > maximum) length /= 2;
                if (length < value.Length - start && text.Length > 0) {
                    yield return Flush();
                    continue;
                }
                // A size too small for a label and one character still has to move forward.
                length = Math.Max(1, length);
                if (length < value.Length - start && char.IsHighSurrogate(value[start + length - 1])) length = length > 1 ? length - 1 : 2;
                string part = value.Substring(start, length);
                if (text.Length > 0) {
                    text.Append('\n');
                    markdown.Append('\n');
                }
                text.Append(prefix).Append(part);
                markdown.Append("- ").Append(EscapeMarkdown(prefix)).Append(EscapeMarkdown(part));
                start += length;
            }
        }
        if (text.Length > 0 || index == 0 && sheetWarnings is { Count: > 0 }) yield return Flush();
    }

    private static IReadOnlyList<string>? BuildSheetWarnings(ExcelSheet sheet) {
        var warnings = new List<string>();
        // The formats load the sheet's cells, so the controls are then counted in the markup around them.
        int formats = sheet.CountConditionalFormatsWithWords();
        int controls = sheet.CountFormControls();
        if (controls > 0) warnings.Add(controls.ToString(CultureInfo.InvariantCulture) + " form or ActiveX control(s) on worksheet '" + sheet.Name + "' were not read, including their captions.");
        if (formats > 0) warnings.Add("Words added by " + formats.ToString(CultureInfo.InvariantCulture) + " conditional number format(s) on worksheet '" + sheet.Name + "' were not read.");
        return warnings.Count == 0 ? null : warnings;
    }

    private static string EscapeMarkdown(string value) {
        var escaped = new StringBuilder(value.Length + 8);
        foreach (char character in value) {
            if (character is '\\' or '`' or '*' or '_' or '[' or ']' or '<' or '>' or '#' or '|') escaped.Append('\\');
            if (character == '\r') continue;
            escaped.Append(character);
            if (character == '\n') escaped.Append("  ");
        }
        return escaped.ToString();
    }
}
