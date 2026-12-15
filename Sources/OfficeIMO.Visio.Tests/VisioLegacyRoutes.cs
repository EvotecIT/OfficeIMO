using OfficeIMO.Legacy;
using OfficeIMO;
using OfficeIMO.Visio;
using Xunit;

/// <summary>A loaded legacy document together with the import report its load delivered.</summary>
internal sealed record VisioImported<TReport>(VisioDocument Value, TReport Report) where TReport : OfficeConversionReport;

/// <summary>Visio 2003 XML bytes together with the report of the save that wrote them.</summary>
internal sealed record VisioXmlOutput(byte[] Value, OfficeConversionReport Report);

/// <summary>Legacy Visio routes through <see cref="VisioDocument.Load(Stream, VisioLoadOptions?, CancellationToken)"/> and Save, keeping the reports for assertions.</summary>
internal static class VisioLegacyRoutes {
    internal static VisioImported<VisioXmlConversionReport> LoadXml(string path, VisioLoadOptions? options = null) =>
        Load<VisioXmlConversionReport>(report => VisioDocument.Load(path, With(options, null, report)));

    internal static VisioImported<VisioXmlConversionReport> LoadXml(Stream stream, VisioPackageType packageType = VisioPackageType.Drawing,
        VisioLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Load<VisioXmlConversionReport>(report => VisioDocument.Load(stream, With(options, packageType, report), cancellationToken));

    internal static VisioImported<LegacyImportReport> LoadBinary(string path, VisioLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Load<LegacyImportReport>(report => VisioDocument.Load(path, With(options, null, report), cancellationToken));

    internal static VisioImported<LegacyImportReport> LoadBinary(Stream stream, VisioPackageType packageType = VisioPackageType.Drawing,
        VisioLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Load<LegacyImportReport>(report => VisioDocument.Load(stream, With(options, packageType, report), cancellationToken));

    /// <summary>Encodes the document as Visio 2003 XML, accepting what the format can't carry, as the report lists it.</summary>
    internal static VisioXmlOutput ToVdx(this VisioDocument document) {
        OfficeConversionReport? report = null;
        byte[] bytes = document.ToBytes(new VisioSaveOptions {
            Format = VisioFileFormat.Vdx, LossPolicy = OfficeLossPolicy.Report, OnReport = written => report = written
        });
        return new VisioXmlOutput(bytes, report!);
    }

    private static VisioImported<TReport> Load<TReport>(Func<Action<OfficeConversionReport>, VisioDocument> load) where TReport : OfficeConversionReport {
        OfficeConversionReport? delivered = null;
        VisioDocument document = load(report => delivered = report);
        return new VisioImported<TReport>(document, Assert.IsType<TReport>(delivered));
    }

    private static VisioLoadOptions With(VisioLoadOptions? options, VisioPackageType? packageType, Action<OfficeConversionReport> onReport) => new() {
        Limits = options?.Limits ?? new VisioLoadLimits(),
        PackageSecurity = options?.PackageSecurity,
        PackageType = packageType ?? options?.PackageType,
        OnReport = onReport
    };
}
