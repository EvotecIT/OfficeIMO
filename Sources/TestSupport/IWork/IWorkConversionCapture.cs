using OfficeIMO.Excel;
using OfficeIMO.Excel.IWork;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.IWork;
using OfficeIMO.Word;
using OfficeIMO.Word.IWork;

namespace OfficeIMO.IWork;

/// <summary>A converted document with the report its adapter delivered through <see cref="OfficeOutputOptions.OnReport"/>.</summary>
/// <remarks>Shared by the iWork tests, AOT smoke and benchmarks, which inspect the report and source projection next to the value.</remarks>
internal class IWorkCapturedConversion<T, TProjection> : IDisposable where T : class, IDisposable {
    private readonly Func<TProjection> _readProjection;
    private TProjection? _projection;
    private bool _projectionRead;

    internal IWorkCapturedConversion(T value, IWorkConversionReport report, IWorkSourceDocument source, Func<TProjection> readProjection) {
        Value = value;
        Report = report;
        Source = source;
        _readProjection = readProjection;
    }

    public T Value { get; }
    public IWorkConversionReport Report { get; }
    public IWorkSourceDocument Source { get; }
    public TProjection Projection {
        get {
            if (!_projectionRead) {
                _projection = _readProjection();
                _projectionRead = true;
            }
            return _projection!;
        }
    }
    public bool IsVisualFallback => Report.ProjectionKind == IWorkProjectionKind.VisualFallback;
    public bool HasLoss => Report.HasLoss;
    public IReadOnlyList<NumbersWorksheetMapping> WorksheetMappings => Report.WorksheetMappings;

    public T RequireValue() => Value;

    public T RequireCompleteEditableReconstruction() {
        try {
            Report.RequireCompleteEditableReconstruction();
            return Value;
        } catch {
            Value.Dispose();
            throw;
        }
    }

    public void ThrowIfLoss() {
        try {
            Report.ThrowIfLoss();
        } catch {
            Value.Dispose();
            throw;
        }
    }

    public void Dispose() => Value.Dispose();
}

internal sealed class PagesConversion(WordDocument value, IWorkConversionReport report, IWorkSourceDocument source)
    : IWorkCapturedConversion<WordDocument, IWorkPagesProjection>(value, report, source, source.ReadPages);

internal sealed class NumbersConversion(ExcelDocument value, IWorkConversionReport report, IWorkSourceDocument source)
    : IWorkCapturedConversion<ExcelDocument, IWorkNumbersProjection>(value, report, source, source.ReadNumbers);

internal sealed class KeynoteConversion(PowerPointDocument value, IWorkConversionReport report, IWorkSourceDocument source)
    : IWorkCapturedConversion<PowerPointDocument, IWorkKeynoteProjection>(value, report, source, source.ReadKeynote);

/// <summary>Converts through the public adapters and keeps the delivered report with the value.</summary>
internal static class IWorkConversionCapture {
    public static PagesConversion ConvertToWord(this IWorkSourceDocument source, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        WordDocument value = source.ToWord(Capture(options, out Func<IWorkConversionReport> report), cancellationToken);
        return new PagesConversion(value, report(), source);
    }

    public static NumbersConversion ConvertToExcel(this IWorkSourceDocument source, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ExcelDocument value = source.ToExcel(Capture(options, out Func<IWorkConversionReport> report), cancellationToken);
        return new NumbersConversion(value, report(), source);
    }

    public static KeynoteConversion ConvertToPowerPoint(this IWorkSourceDocument source, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        PowerPointDocument value = source.ToPowerPoint(Capture(options, out Func<IWorkConversionReport> report), cancellationToken);
        return new KeynoteConversion(value, report(), source);
    }

    public static async Task<PagesConversion> ConvertToWordAsync(this IWorkSourceDocument source, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        OfficeConversionResult<WordDocument> result = await source.ToWordAsync(options, cancellationToken).ConfigureAwait(false);
        return new PagesConversion(result.Value, (IWorkConversionReport)result.Report, source);
    }

    public static async Task<NumbersConversion> ConvertToExcelAsync(this IWorkSourceDocument source, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        OfficeConversionResult<ExcelDocument> result = await source.ToExcelAsync(options, cancellationToken).ConfigureAwait(false);
        return new NumbersConversion(result.Value, (IWorkConversionReport)result.Report, source);
    }

    public static async Task<KeynoteConversion> ConvertToPowerPointAsync(this IWorkSourceDocument source, IWorkConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        OfficeConversionResult<PowerPointDocument> result = await source.ToPowerPointAsync(options, cancellationToken).ConfigureAwait(false);
        return new KeynoteConversion(result.Value, (IWorkConversionReport)result.Report, source);
    }

    private static IWorkConversionOptions Capture(IWorkConversionOptions? options, out Func<IWorkConversionReport> report) {
        IWorkConversionOptions capturing = options?.Clone() ?? new IWorkConversionOptions();
        Action<OfficeConversionReport>? caller = capturing.OnReport;
        IWorkConversionReport? delivered = null;
        capturing.OnReport = finished => {
            delivered = (IWorkConversionReport)finished;
            caller?.Invoke(finished);
        };
        report = () => delivered ?? throw new InvalidOperationException("The adapter delivered no report.");
        return capturing;
    }
}
