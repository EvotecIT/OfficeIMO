using OfficeIMO.IWork;

namespace OfficeIMO.Word.IWork;

/// <summary>A converted WordDocument with the source projection and report it was built from.</summary>
internal sealed class PagesWordConversion : IDisposable {
    internal PagesWordConversion(WordDocument value, IWorkPagesProjection projection, IWorkConversionReport report) {
        Value = value;
        Projection = projection;
        Report = report;
    }

    internal WordDocument Value { get; }
    internal IWorkPagesProjection Projection { get; }
    internal IWorkConversionReport Report { get; }

    public void Dispose() => Value.Dispose();
}
