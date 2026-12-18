using OfficeIMO.Core.Internal;
using OfficeIMO.Csv;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Writes the rows of a tree source as CSV or TSV through the CSV engine: its UTF-8 row path when the rows hold UTF-8
/// cells, otherwise its streaming data-reader writer.
/// </summary>
internal static class CsvTableOutput {
    public static OfficeConversionReport Write(StructuredDataReader rows, Stream output, string source, bool tsv) {
        string target = tsv ? "TSV" : "CSV";
        DataConversionContext context = rows.Context;
        if (rows.TableCount > 1) {
            var names = new List<string>();
            do {
                names.Add(rows.TableName);
            } while (rows.NextResult());

            throw new InvalidDataException("The data holds " + names.Count.ToString(CultureInfo.InvariantCulture)
                + " tables, but " + target + " holds one. Choose one with Select: " + string.Join(", ", names) + ".");
        }

        CsvSaveOptions save = context.Options.CreateCsvSave(tsv);
        if (rows.IsPositional) save.IncludeHeaderRow = false;
        IReadOnlyList<OfficeDiagnostic> written = Array.Empty<OfficeDiagnostic>();
#if NET8_0_OR_GREATER
        if (rows.HasUtf8Cells) {
            // The input is UTF-8 but the destination may require a lossy transcoding.
            // Check after disposal so a replacement in the final buffered row is reported.
            var loss = save.Encoding is null or System.Text.UTF8Encoding ? null : CsvEncodingLoss.Track(save);
            WriteUtf8(rows, output, save);
            if (loss?.Occurred == true) written = new[] { OfficeOutputBytes.EncodingLoss(save.Encoding!, target) };
        } else {
            written = CsvDocument.WriteDataReader(output, rows, save, leaveOpen: true, context.CancellationToken).Diagnostics;
        }
#else
        written = CsvDocument.WriteDataReader(output, rows, save, leaveOpen: true, context.CancellationToken).Diagnostics;
#endif
        context.ThrowIfLossNotAllowed(source, target);
        return context.CreateReport(source, target).WithAddedDiagnostics(written);
    }

#if NET8_0_OR_GREATER
    private static void WriteUtf8(StructuredDataReader rows, Stream output, CsvSaveOptions save) {
        int count = rows.FieldCount;
        if (count <= 0) throw new InvalidOperationException("Data reader must expose at least one field.");
        var columns = new string[count];
        for (int i = 0; i < count; i++) columns[i] = rows.GetName(i);
        using CsvRowWriter writer = CsvDocument.CreateRowWriter(output, save, leaveOpen: true);
        writer.WriteTextRows(columns, Array.Empty<string?[]>());
        if (rows.CanWriteJsonRows) {
            rows.WriteJsonRows(writer);
            return;
        }

        while (rows.Read()) writer.WriteUtf8Row(count, rows, static (reader, ordinal) => reader.GetUtf8(ordinal));
    }
#endif
}
