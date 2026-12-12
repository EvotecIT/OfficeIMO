using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>A root formula slot, including inactive system slots. The expression is untrusted report content.</summary>
/// <param name="Ordinal">Zero-based native slot number.</param>
/// <param name="Name">Stored formula name.</param>
/// <param name="Kind">Native slot kind. Calculated fields use zero.</param>
/// <param name="Expression">Verbatim source, empty for an inactive slot.</param>
/// <param name="Dependencies">Declared references in native order. These can include dormant references.</param>
public sealed record CrystalFormula(int Ordinal, string Name, int Kind, string Expression, IReadOnlyList<CrystalFormulaReference> Dependencies);

/// <summary>One authored dependency. Pool and index are native identifiers scoped to this definition.</summary>
public sealed record CrystalFormulaReference(string Name, int Pool, int Index);

public static partial class CrystalReportImport {
    /// <summary>Reads root formula declarations without running the report or accessing saved rows.</summary>
    public static IReadOnlyList<CrystalFormula> ReadFormulas(string path, CrystalReportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadFormulas(source, options, cancellationToken);
    }

    /// <summary>Reads root formula declarations, including unsupported expressions. Leaves the source open.</summary>
    public static IReadOnlyList<CrystalFormula> ReadFormulas(Stream source, CrystalReportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = options?.Limits?.Clone() ?? new OfficeLegacyImportLimits();
        return ReadNative(() => CrystalReportProgram.ReadFormulas(
            ReadDefinitionPayload(source, options?.FormatKey, limits, cancellationToken), limits, cancellationToken));
    }

    /// <summary>Reads typed root parameter declarations without executing formulas or loading saved values.</summary>
    public static IReadOnlyList<ReportParameter> ReadParameters(string path, CrystalReportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadParameters(source, options, cancellationToken);
    }

    /// <summary>Reads typed root parameter declarations and leaves the source open.</summary>
    /// <remarks>Throws for an unsupported declaration instead of returning a partial list. Does not check prompt values or bindings.</remarks>
    public static IReadOnlyList<ReportParameter> ReadParameters(Stream source, CrystalReportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = options?.Limits?.Clone() ?? new OfficeLegacyImportLimits();
        return ReadNative(() => CrystalParameterReader.ReadRootDeclarations(
            ReadDefinitionPayload(source, options?.FormatKey, limits, cancellationToken), limits, cancellationToken));
    }

    /// <summary>Extracts the unfiltered root snapshot as SavedRecords for data exports only.</summary>
    /// <remarks>May expose rows hidden by report filters. No selection, formula, subreport or layout is applied.</remarks>
    public static ReportResult ExtractSavedRecords(string path, CrystalReportOptions options, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ExtractSavedRecords(source, options, cancellationToken);
    }

    /// <summary>Extracts the unfiltered root snapshot without executing the report. Leaves the source open.</summary>
    /// <remarks>May expose rows hidden by report filters. Use Load with useSavedData for report semantics.</remarks>
    public static ReportResult ExtractSavedRecords(Stream source, CrystalReportOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        var key = options.FormatKey ?? throw CrystalDefinitionPayload.FormatKeyRequired("SavedRecordsStream");
        using var table = ReadNative(() => ReadSavedData(source, key, options.Limits, cancellationToken));
        var columns = table.Columns.Cast<DataColumn>().ToDictionary(c => c.ColumnName, c => c.ColumnName, StringComparer.Ordinal);
        var dataset = new ReportDataset(table.TableName, columns) { SavedRows = table };
        var definition = new ReportDefinition("Crystal-SavedRecords", [dataset], [], CultureInfo.InvariantCulture);
        return definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Csv | ReportOutputs.DataJson | ReportOutputs.DataXml)
            .Prepare(new ReportRunOptions(), cancellationToken).Run(cancellationToken);
    }

    private static T ReadNative<T>(Func<T> read) {
        try {
            return read();
        } catch (NotSupportedException error) {
            throw new ReportException("CRYSTAL_PROFILE_UNSUPPORTED", "Report", "Unsupported Crystal report profile.", error);
        } catch (Exception error) when (error is InvalidDataException or EndOfStreamException) {
            throw new ReportException("CRYSTAL_INPUT_INVALID", "Report", "Invalid Crystal report content.", error);
        }
    }
}

internal sealed partial class CrystalReportProgram {
    internal static IReadOnlyList<CrystalFormula> ReadFormulas(byte[] data, OfficeLegacyImportLimits limits, CancellationToken token) {
        var reader = new CrystalReportProgram([], null, limits, null);
        var records = new CrystalRecordReader(data);
        var result = new List<CrystalFormula>();
        int remaining = limits.MaxItems;
        while (records.Remaining > 0) {
            token.ThrowIfCancellationRequested();
            var wrapper = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag != 0x0077) continue;
            if (schema != Schema) throw Unsupported("Formula record schema");
            var header = reader.ReadFormulaHeader(wrapper);
            if (remaining <= header.Dependencies.Length)
                throw new OfficeInspectionResourceLimitException("crystal-formulas", nameof(limits.MaxItems), limits.MaxItems);
            remaining -= 1 + header.Dependencies.Length;
            var dependencies = Array.ConvertAll(header.Dependencies, r => new CrystalFormulaReference(r.Name, r.Pool, r.Index));
            result.Add(new CrystalFormula(result.Count, header.Name, header.Kind, header.Source, Array.AsReadOnly(dependencies)));
        }
        return result.AsReadOnly();
    }
}
