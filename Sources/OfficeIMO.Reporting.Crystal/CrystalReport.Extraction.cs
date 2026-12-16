using System.Data;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>A formula stored in a report. The expression is untrusted report content and is never executed by reading it.</summary>
public sealed class CrystalFormula {
    internal CrystalFormula(string name, int kind, string expression, IReadOnlyList<string> dependencies) {
        Name = name;
        Kind = kind;
        Expression = expression;
        Dependencies = dependencies;
    }

    /// <summary>Gets the formula name. Record and group selection are listed under their own names.</summary>
    public string Name { get; }

    /// <summary>Gets the formula source as stored in the report.</summary>
    public string Expression { get; }

    /// <summary>Gets the names of the fields, parameters and formulas the report lists as used by this formula.</summary>
    public IReadOnlyList<string> Dependencies { get; }

    /// <summary>The stored slot kind. Calculated fields use zero.</summary>
    internal int Kind { get; }
}

public static partial class CrystalReport {
    /// <summary>Reads the formulas of the main report without running it or reading saved rows.</summary>
    public static IReadOnlyList<CrystalFormula> ReadFormulas(string path, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadFormulas(source, options, cancellationToken);
    }

    /// <summary>Reads the formulas of the main report, including ones the engine cannot run. Leaves the source open.</summary>
    public static IReadOnlyList<CrystalFormula> ReadFormulas(Stream source, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = (options ?? new CrystalReportLoadOptions()).EffectiveLimits();
        return ReadNative(() => CrystalReportProgram.ReadFormulas(
            ReadDefinitionPayload(source, options?.FormatKey, limits, cancellationToken), limits, cancellationToken));
    }

    /// <summary>Reads the parameters of the main report without running formulas or reading saved values.</summary>
    public static IReadOnlyList<ReportParameter> ReadParameters(string path, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadParameters(source, options, cancellationToken);
    }

    /// <summary>Reads the parameters of the main report and leaves the source open.</summary>
    /// <remarks>Throws for an unsupported declaration instead of returning a partial list. Does not check prompt values or bindings.</remarks>
    public static IReadOnlyList<ReportParameter> ReadParameters(Stream source, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = (options ?? new CrystalReportLoadOptions()).EffectiveLimits();
        return ReadNative(() => CrystalParameterReader.ReadRootDeclarations(
            ReadDefinitionPayload(source, options?.FormatKey, limits, cancellationToken), limits, cancellationToken));
    }

    /// <summary>Reads the rows saved in the report, before any report filter, sorting or formula.</summary>
    /// <remarks>
    /// The result can contain rows that the report itself hides. To get the rows the report shows, load it with
    /// <see cref="CrystalReportLoadOptions.UseSavedData"/> and call <see cref="ReportDocument.ToDataTable"/>.
    /// </remarks>
    /// <exception cref="ReportException">The file has no readable saved rows, or they are encrypted and no format key was supplied.</exception>
    public static DataTable ReadSavedRecords(string path, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadSavedRecords(source, options, cancellationToken);
    }

    /// <summary>Reads the rows saved in the report, before any report filter, sorting or formula. Leaves the source open.</summary>
    /// <remarks>The result can contain rows that the report itself hides.</remarks>
    /// <exception cref="ReportException">The file has no readable saved rows, or they are encrypted and no format key was supplied.</exception>
    public static DataTable ReadSavedRecords(Stream source, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        return ReadNative(() => ReadSavedData(source, options?.FormatKey, (options ?? new CrystalReportLoadOptions()).EffectiveLimits(), cancellationToken));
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
    internal static IReadOnlyList<CrystalFormula> ReadFormulas(byte[] data, LegacyImportLimits limits, CancellationToken token) {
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
                throw OfficeInspectionLimit.Exceeded("crystal-formulas", nameof(limits.MaxItems), limits.MaxItems);
            remaining -= 1 + header.Dependencies.Length;
            // Every report has system slots that stay empty until they are used.
            if (header.Source.Length == 0) continue;
            result.Add(new CrystalFormula(header.Name, header.Kind, header.Source,
                Array.AsReadOnly(Array.ConvertAll(header.Dependencies, reference => reference.Name))));
        }
        return result.AsReadOnly();
    }
}
