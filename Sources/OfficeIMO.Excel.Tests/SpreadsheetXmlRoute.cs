using OfficeIMO.Excel;

namespace OfficeIMO;

/// <summary>Reads and writes XML Spreadsheet 2003 through Load and Save, keeping the report each one delivers.</summary>
internal static class SpreadsheetXmlRoute {
    internal static OfficeConversionResult<ExcelDocument> Import(string path, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Import(settings => ExcelDocument.Load(path, settings, cancellationToken), options);

    internal static OfficeConversionResult<ExcelDocument> Import(byte[] bytes, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) {
        using var input = new MemoryStream(bytes, writable: false);
        return Import(input, options, cancellationToken);
    }

    internal static OfficeConversionResult<ExcelDocument> Import(Stream stream, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Import(settings => ExcelDocument.Load(stream, settings, cancellationToken), options);

    /// <summary>Writes the workbook as XML with its loss reported, not refused, as a caller reviewing the report would.</summary>
    internal static OfficeConversionResult<byte[]> Export(ExcelDocument document, ExcelSaveOptions? options = null) {
        ExcelSaveOptions settings = options?.Clone() ?? new ExcelSaveOptions();
        settings.Format = ExcelFileFormat.SpreadsheetMl2003;
        settings.LossPolicy = OfficeLossPolicy.Report;
        using var output = new MemoryStream();
        OfficeConversionReport report = document.Save(output, settings);
        return new OfficeConversionResult<byte[]>(output.ToArray(), report);
    }

    private static OfficeConversionResult<ExcelDocument> Import(Func<ExcelLoadOptions, ExcelDocument> load, ExcelLoadOptions? options) {
        ExcelLoadOptions settings = options ?? new ExcelLoadOptions();
        OfficeConversionReport? report = null;
        settings.OnReport = loaded => report = loaded;
        ExcelDocument document = load(settings);
        return new OfficeConversionResult<ExcelDocument>(document, report!);
    }
}
