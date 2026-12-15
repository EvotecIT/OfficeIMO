using OfficeIMO.IWork;

namespace OfficeIMO.PowerPoint.IWork;

/// <summary>A converted PowerPointDocument with the source projection and report it was built from.</summary>
internal sealed class KeynotePowerPointConversion : IDisposable {
    internal KeynotePowerPointConversion(PowerPointDocument value, IWorkKeynoteProjection projection, IWorkConversionReport report) {
        Value = value;
        Projection = projection;
        Report = report;
    }

    internal PowerPointDocument Value { get; }
    internal IWorkKeynoteProjection Projection { get; }
    internal IWorkConversionReport Report { get; }

    public void Dispose() => Value.Dispose();
}
