using System.Data.Common;
using OfficeIMO.Csv;
using OfficeIMO.Data;

namespace OfficeIMO.Data.Conversions;

/// <summary>Conversions with a workbook on either side, through the providers in <see cref="DataConversionOptions.Formats"/>.</summary>
internal static class WorkbookConversion {
    public static OfficeConversionReport ConvertTo(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions? requested, CancellationToken cancellationToken) {
        DataConversionOptions options = DataConversionOptions.CreateEffective(requested);
        return DataConversionEngine.Write(output, options, cancellationToken, limited => Convert(input, source, limited, target, options, cancellationToken));
    }

    private static OfficeConversionReport Convert(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions options, CancellationToken cancellationToken) {
        OfficeTableFormat? reader = DataFormats.IsWorkbook(source) ? Provider(options, source) : null;
        OfficeTableFormat? writer = DataFormats.IsWorkbook(target) ? Provider(options, target) : null;
        Stream? spooled = null;
        try {
            if (!input.CanSeek) input = spooled = DataConversionEngine.Spool(input, cancellationToken, source, options);
            OfficeConversionReport report = reader != null && writer != null
                ? WorkbookToWorkbook(input, source, reader, output, target, writer, options, cancellationToken)
                : reader != null
                    ? FromWorkbook(input, source, reader, output, target, options, cancellationToken)
                    : ToWorkbook(input, source, output, target, writer!, options, cancellationToken);
            if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return report;
        } finally {
            spooled?.Dispose();
        }
    }

    internal static OfficeTableFormat? FindProvider(DataConversionOptions? options, DataFormat format) {
        string id = DataFormats.Id(format);
        if (options != null) {
            foreach (OfficeTableFormat provider in options.Formats) {
                if (provider.Formats.Contains(id, StringComparer.OrdinalIgnoreCase)) return provider;
            }
        }

        return null;
    }

    internal static OfficeTableFormat Provider(DataConversionOptions? options, DataFormat format) =>
        FindProvider(options, format) ?? throw new NotSupportedException(DataFormats.Name(format) + " needs a format provider from " + DataFormats.ProviderHint(format) + ".");

    private static OfficeConversionReport WorkbookToWorkbook(Stream input, DataFormat source, OfficeTableFormat reader, Stream output,
        DataFormat target, OfficeTableFormat writer, DataConversionOptions options, CancellationToken cancellationToken) {
        string sourceName = DataFormats.Name(source), targetName = DataFormats.Name(target);
        if (options.Sheet != null || options.Range != null)
            throw RequestInvalid("A sheet or range selects data for CSV, TSV and other data formats; a workbook-to-workbook conversion keeps every sheet.", sourceName, targetName);

        long start = input.Position;
        if (ReferenceEquals(reader, writer) && reader.Convert(input, DataFormats.Id(source), output, DataFormats.Id(target), cancellationToken) is { } native)
            return new OfficeConversionReport(sourceName, targetName, diagnostics: native);

        var valuesOnly = new OfficeDiagnostic("DATA_WORKBOOK_VALUES_ONLY", OfficeDiagnosticSeverity.Warning,
            "Only cell values are copied between these workbook formats; formatting, formulas and other workbook features are not kept.",
            format: sourceName + " to " + targetName, lossKind: OfficeConversionLossKind.Omission);
        // This loss is known before anything is written, so the Fail loss policy leaves the output untouched.
        if (options.LossPolicy == OfficeLossPolicy.Fail) new OfficeConversionReport(sourceName, targetName, diagnostics: new[] { valuesOnly }).ThrowIfLoss();

        input.Position = start;
        IReadOnlyList<string> names = reader.ReadTableNames(input, DataFormats.Id(source), cancellationToken);
        input.Position = start;
        // Every row, the first included, is copied as cell values rather than read as column names.
        using DbDataReader rows = reader.OpenReader(input, DataFormats.Id(source), new OfficeTableReadRequest { HasHeaderRow = false }, cancellationToken);
        var diagnostics = new List<OfficeDiagnostic>(writer.Write(output, DataFormats.Id(target), Tables(rows, names), cancellationToken)) { valuesOnly };
        return new OfficeConversionReport(sourceName, targetName, itemsWritten: names.Count, diagnostics: diagnostics);
    }

    private static IEnumerable<OfficeTable> Tables(DbDataReader rows, IReadOnlyList<string> names) {
        int index = 0;
        do {
            yield return new OfficeTable(index < names.Count ? names[index] : "Sheet" + (index + 1).ToString(CultureInfo.InvariantCulture), rows, includeHeaderRow: false);
            index++;
        } while (rows.NextResult());
    }

    private static OfficeConversionReport FromWorkbook(Stream input, DataFormat source, OfficeTableFormat reader, Stream output,
        DataFormat target, DataConversionOptions options, CancellationToken cancellationToken) {
        string sourceName = DataFormats.Name(source), targetName = DataFormats.Name(target), id = DataFormats.Id(source);
        var context = new DataConversionContext(DataConversionEngine.Normalize(options, target), cancellationToken);
        long start = input.Position;
        IReadOnlyList<string> names = reader.ReadTableNames(input, id, cancellationToken);
        input.Position = start;
        string? sheet = context.Options.Sheet;
        if (sheet != null) {
            sheet = names.FirstOrDefault(name => string.Equals(name, sheet, StringComparison.OrdinalIgnoreCase))
                ?? throw RequestInvalid("Sheet '" + sheet + "' was not found. The workbook has: " + string.Join(", ", names) + ".", sourceName, targetName);
        }

        if (!DataFormats.IsTable(target)) {
            var request = new OfficeTableReadRequest { Table = sheet, Range = context.Options.Range };
            using DataEventReader events = new TableEventReader(() => {
                input.Position = start;
                return reader.OpenReader(input, id, request, cancellationToken);
            }, context.Options.InferTypes ?? false, positional: false, sheet == null ? names : null, context);
            using DataEventWriter writer = DataConversionEngine.CreateWriter(output, target, context, 1, DataFormat.Csv);
            return DataConversionEngine.Run(events, writer, context, sourceName, targetName);
        }

        // CSV and TSV hold one sheet: the requested one, or the first.
        if (names.Count == 0) throw RequestInvalid("The workbook has no worksheets.", sourceName, targetName);
        CsvSaveOptions save = context.Options.CreateCsvSave(target == DataFormat.Tsv);
        OfficeConversionReport written;
        using (DbDataReader rows = reader.OpenReader(input, id,
                   new OfficeTableReadRequest { Table = sheet ?? names[0], Range = context.Options.Range, HasHeaderRow = save.IncludeHeaderRow }, cancellationToken)) {
            DataConversionEngine.CheckColumns(rows.FieldCount, context);
            written = CsvDocument.WriteDataReader(output, rows, save, leaveOpen: true, cancellationToken);
        }

        return context.CreateReport(sourceName, targetName).WithAddedDiagnostics(written.Diagnostics);
    }

    private static OfficeConversionReport ToWorkbook(Stream input, DataFormat source, Stream output, DataFormat target,
        OfficeTableFormat writer, DataConversionOptions options, CancellationToken cancellationToken) {
        string sourceName = DataFormats.Name(source), targetName = DataFormats.Name(target);
        // A headerless CSV or TSV writes no header row of generated names.
        bool headers = !(DataFormats.IsTable(source) && options.CsvReader is { HasHeaderRow: false, Headers: null });
        using StructuredDataReader rows = StructuredDataReader.Create(input, source, options, owned: null, text: false, cancellationToken);
        string fallback = rows.Context.Options.Sheet ?? "Data";
        IReadOnlyList<OfficeDiagnostic> written = writer.Write(output, DataFormats.Id(target), Tables(rows, fallback, headers), cancellationToken);
        OfficeConversionReport report = rows.Context.CreateReport(sourceName, targetName);
        return written.Count == 0 ? report
            : new OfficeConversionReport(report.Source, report.Target, report.OutputPath, report.ItemsWritten, report.Elapsed, report.Diagnostics.Concat(written));
    }

    private static IEnumerable<OfficeTable> Tables(StructuredDataReader rows, string fallback, bool headers) {
        do {
            yield return new OfficeTable(rows.TableName.Length == 0 ? fallback : rows.TableName, rows, headers);
        } while (rows.NextResult());
    }

    /// <summary>A request the workbook cannot satisfy, such as a sheet it does not have.</summary>
    internal static OfficeConversionException RequestInvalid(string message, string source, string target) =>
        new(message, new OfficeConversionReport(source, target, diagnostics: new[] {
            new OfficeDiagnostic(OfficeDiagnosticCodes.ConversionRequestInvalid, OfficeDiagnosticSeverity.Error, message, format: source)
        }));
}
