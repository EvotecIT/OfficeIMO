using System.Data;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>A formula stored in a report. The expression is untrusted report content and is never executed by reading it.</summary>
public sealed class CrystalFormula {
    internal CrystalFormula(string name, int kind, string expression, IReadOnlyList<string> dependencies, CrystalFormulaSyntax syntax) {
        Name = name;
        Kind = kind;
        Syntax = syntax;
        Expression = expression;
        Dependencies = dependencies;
    }

    /// <summary>The position that references in the file use for this formula.</summary>
    internal int Slot { get; set; }

    /// <summary>Gets the formula name. Record and group selection are listed under their own names.</summary>
    public string Name { get; }

    /// <summary>Gets the formula source as stored in the report.</summary>
    public string Expression { get; }

    /// <summary>Gets the names of the fields, parameters and formulas the report lists as used by this formula.</summary>
    public IReadOnlyList<string> Dependencies { get; }

    /// <summary>The stored language, Crystal, Basic or Unknown.</summary>
    public CrystalFormulaSyntax Syntax { get; }

    /// <summary>What the expression controls, independent of its display name.</summary>
    public CrystalFormulaPurpose Purpose => Kind switch {
        0 => CrystalFormulaPurpose.Calculation, 1 => CrystalFormulaPurpose.RecordSelection, 2 => CrystalFormulaPurpose.GroupSelection, 5 => CrystalFormulaPurpose.GroupOrder,
        6 => CrystalFormulaPurpose.Formatting, 23 => CrystalFormulaPurpose.SavedDataSelection, _ => CrystalFormulaPurpose.Unknown
    };

    /// <summary>The stored slot kind. Calculated fields use zero.</summary>
    internal int Kind { get; }
    internal CrystalSavedFieldType? ResultType { get; init; }
    internal (byte Selector, bool Field, bool Summary, bool Printing, bool CurrentDate, bool Formula,
        bool Variable, bool RunningTotal, bool FieldEvaluation)? Evaluation { get; init; }
    internal IReadOnlyList<(string Name, int Pool, int Index)> Operands { get; init; } = [];
}

public static partial class CrystalReport {
    /// <summary>Reads the formulas of the main report without running it or reading saved rows. Use <see cref="ReadDefinition(string, CrystalReportLoadOptions?, CancellationToken)"/> for formulas, parameters and layout in one call.</summary>
    public static IReadOnlyList<CrystalFormula> ReadFormulas(string path, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadFormulas(source, options, cancellationToken);
    }

    /// <summary>Reads the formulas of the main report, including ones the engine cannot run. Leaves the stream open.</summary>
    public static IReadOnlyList<CrystalFormula> ReadFormulas(Stream stream, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = (options ?? new CrystalReportLoadOptions()).EffectiveLimits();
        return ReadNative(() => CrystalReportProgram.ReadFormulas(
            ReadDefinitionPayload(stream, options?.FormatKey, limits, cancellationToken), limits, cancellationToken));
    }

    /// <summary>Reads the parameters of the main report without running formulas or reading saved values.</summary>
    public static IReadOnlyList<ReportParameter> ReadParameters(string path, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var source = File.OpenRead(path);
        return ReadParameters(source, options, cancellationToken);
    }

    /// <summary>Reads the parameters of the main report and leaves the stream open.</summary>
    /// <remarks>Throws for an unsupported declaration instead of returning a partial list. Does not check prompt values or bindings.</remarks>
    public static IReadOnlyList<ReportParameter> ReadParameters(Stream stream, CrystalReportLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var limits = (options ?? new CrystalReportLoadOptions()).EffectiveLimits();
        return ReadNative(() => CrystalParameterReader.ReadRootDeclarations(
            ReadDefinitionPayload(stream, options?.FormatKey, limits, cancellationToken), limits, cancellationToken));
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

    /// <summary>Reads the rows saved in the report, before any report filter, sorting or formula. Leaves the stream open.</summary>
    /// <remarks>The result can contain rows that the report itself hides.</remarks>
    /// <exception cref="ReportException">The file has no readable saved rows, or they are encrypted and no format key was supplied.</exception>
    public static DataTable ReadSavedRecords(Stream stream, CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        return ReadNative(() => ReadSavedData(stream, options?.FormatKey, (options ?? new CrystalReportLoadOptions()).EffectiveLimits(), cancellationToken));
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
        int characters = limits.MaxTextCharacters;
        var records = new CrystalRecordReader(data);
        var result = new List<CrystalFormula>();
        int remaining = limits.MaxItems;
        while (records.Remaining > 0) {
            token.ThrowIfCancellationRequested();
            var wrapper = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag != 0x0077) continue;
            if (schema != Schema) throw Unsupported("Formula record schema");
            if (ReadSourceFormula(wrapper, limits, ref characters, ref remaining, out _) is { } formula) result.Add(formula);
        }
        return new ReportReadOnlyList<CrystalFormula>(result);
    }

    internal static CrystalTotal ReadSourceTotal(CrystalRecordReader wrapper, bool running, LegacyImportLimits limits,
        ref int characters, int major, out int? crossTab, out bool complete, bool chart = false) {
        static bool Known((string Name, int Pool, int Index) field) =>
            field.Name.Length > 0 && field.Pool is 0 or 1 && field.Index != 0xffff;

        crossTab = null;
        if (!running) {
            var summary = ReadSummaryRecord(wrapper, limits.MaxTextCharacters, ref characters);
            if (summary.Kind == 0 && summary.Level is > 0 and <= byte.MaxValue && !chart) crossTab = summary.Level;
            else Require(chart ? summary.Kind == 2 && summary.Level == 0 : summary.Kind == 1, "Summary scope");
            var operation = SummaryOperation(summary.Operation, major == 11, major == 14);
            bool count = operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount;
            complete = Known(summary.Field) && (count
                ? !summary.Percentage && MatchesSummaryType(summary.Metadata, CrystalSavedFieldType.Int32, 4)
                : MatchesSummaryType(summary.Metadata.Fork(), CrystalSavedFieldType.Number, 8)
                    || !summary.Percentage && MatchesSummaryType(summary.Metadata, CrystalSavedFieldType.Currency, 8));
            return new CrystalTotal(null, summary.Field.Name, PublicOperation(operation)) {
                Binding = (summary.Field.Pool, summary.Field.Index),
                GroupLevel = chart || crossTab.HasValue ? null : summary.Level, AsPercentage = summary.Percentage
            };
        }

        var header = ReadRunningHeader(wrapper, limits.MaxTextCharacters, ref characters);
        Require(header.Name.Length > 1 && header.Evaluation is 0 or 1, "Running total evaluation");
        complete = Known(header.Field) && MatchesRunningType(header.Metadata, header.Type, major == 14);
        (string Name, int Pool, int Index)? change = null;
        if (header.Evaluation == 1) {
            var reference = wrapper.ReadReference(limits.MaxTextCharacters, ref characters);
            complete &= reference.Pool == 0 && Known(reference);
            change = reference;
        }
        Require(wrapper.ReadUInt16() == 0 && wrapper.Remaining == 0, "Running total reset");
        return new CrystalTotal(header.Name, header.Field.Name, PublicOperation(SummaryOperation(header.Operation, major == 11, major == 14))) {
            Binding = (header.Field.Pool, header.Field.Index),
            Change = change
        };
    }

    private static CrystalTotalOperation PublicOperation(ReportSummaryOperation operation) => operation switch {
        ReportSummaryOperation.Sum => CrystalTotalOperation.Sum,
        ReportSummaryOperation.Average => CrystalTotalOperation.Average,
        ReportSummaryOperation.SampleStandardDeviation => CrystalTotalOperation.SampleStandardDeviation,
        ReportSummaryOperation.Maximum => CrystalTotalOperation.Maximum,
        ReportSummaryOperation.Minimum => CrystalTotalOperation.Minimum,
        ReportSummaryOperation.Count => CrystalTotalOperation.Count,
        ReportSummaryOperation.DistinctCount => CrystalTotalOperation.DistinctCount,
        _ => throw Unsupported("Summary operation")
    };

    internal static CrystalFormula? ReadSourceFormula(CrystalRecordReader wrapper, LegacyImportLimits limits,
        ref int characters, ref int remaining, out bool complete) {
        var header = ReadFormulaHeader(wrapper, limits.MaxTextCharacters, ref characters);
        if (remaining <= header.Dependencies.Length)
            throw OfficeInspectionLimit.Exceeded("crystal-formulas", nameof(limits.MaxItems), limits.MaxItems);
        remaining -= 1 + header.Dependencies.Length;
        // Preserve the text even when the expression attributes are not understood. Empty
        // system slots are also checked, so an unfamiliar operand cannot silently disappear.
        CrystalSavedFieldType? resultType = null;
        complete = header.Metadata.Remaining == 12 && header.Formula.Remaining == 19;
        if (complete) {
            // A shared write carries its own marker. Check the execution site, dependency
            // shape and result type even when the ordinary all-zero marker was supplied.
            try {
                if (header.Kind == 0 && IsSharedProgram(header.Formula, header.Name, header.Source, out bool basic)) {
                    var role = header.Dependencies.Length != 0 ? SharedNumberRole.Update
                        : (CrystalSavedFieldType)header.Metadata.PeekByte(0) == CrystalSavedFieldType.String
                            ? SharedNumberRole.Reset : SharedNumberRole.Total;
                    complete = header.Dependencies.All(field => field.Pool == 0)
                        && SharedAttributes(header.Metadata.Fork(), header.Formula.Fork(), wrapper, role, basic);
                } else complete = wrapper.Matches(new byte[4]);
            } catch (ReportException) {
                complete = false;
            }
            try {
                resultType = ReadDeclarativeType(header.Metadata);
            } catch (Exception error) when (error is ReportException or InvalidDataException) {
                complete = false;
            }
            for (int i = 0; i < 19; i++) {
                byte value = header.Formula.PeekByte(i);
                if (header.Kind == 6 && i == 0) {
                    if (value is not (1 or 2 or 22 or 23)) complete = false;
                } else if (i is 2 or 4 or 6 or 8 or 10 or 12 or 14 or 15 or 16) {
                    if (value > 1) complete = false;
                } else if (value != 0) complete = false;
            }
        }
        if (header.Source.Length == 0) {
            complete &= header.Kind is 1 or 2 or 23 && header.Dependencies.Length == 0;
            return null;
        }
        var syntax = header.Formula.Remaining == 19
            ? header.Formula.PeekByte(15) switch { 0 => CrystalFormulaSyntax.Crystal, 1 => CrystalFormulaSyntax.Basic, _ => CrystalFormulaSyntax.Unknown }
            : CrystalFormulaSyntax.Unknown;
        return new CrystalFormula(header.Name, header.Kind, header.Source,
            new ReportReadOnlyList<string>(header.Dependencies.Select(reference => reference.Name)), syntax) {
                ResultType = resultType, Operands = Array.AsReadOnly(header.Dependencies),
                Evaluation = header.Formula.Remaining == 19
                    ? (header.Formula.PeekByte(0), Flag(2), Flag(4), Flag(6), Flag(8), Flag(10), Flag(12), Flag(14), Flag(16))
                    : null
            };

        bool Flag(int index) => header.Formula.PeekByte(index) == 1;
    }
}
