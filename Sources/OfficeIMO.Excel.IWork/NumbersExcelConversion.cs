using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

/// <summary>A converted ExcelDocument with the source projection and report it was built from.</summary>
internal sealed class NumbersExcelConversion : IDisposable {
    internal NumbersExcelConversion(ExcelDocument value, IWorkNumbersProjection projection, IWorkConversionReport report) {
        Value = value;
        Projection = projection;
        Report = report;
    }

    internal ExcelDocument Value { get; }
    internal IWorkNumbersProjection Projection { get; }
    internal IWorkConversionReport Report { get; }

    public void Dispose() => Value.Dispose();
}
