namespace OfficeIMO.Csv;

internal interface ICsvDataReaderPositionSource
{
    int? CurrentPhysicalLineNumber { get; }

    int? CurrentPhysicalEndLineNumber { get; }
}
