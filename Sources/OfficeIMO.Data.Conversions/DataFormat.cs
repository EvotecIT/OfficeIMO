namespace OfficeIMO.Data.Conversions;

/// <summary>
/// The formats <see cref="DataConversion.Convert(Stream, DataFormat, Stream, DataFormat, DataConversionOptions?, CancellationToken)"/>
/// reads and writes. Workbook formats are read and written by a provider in <see cref="DataConversionOptions.Formats"/>.
/// </summary>
public enum DataFormat {
    /// <summary>JSON (RFC 8259).</summary>
    Json,
    /// <summary>JSON Lines: one JSON value per line.</summary>
    JsonLines,
    /// <summary>YAML 1.2, including multi-document streams.</summary>
    Yaml,
    /// <summary>XML 1.0.</summary>
    Xml,
    /// <summary>Comma-separated values (RFC 4180).</summary>
    Csv,
    /// <summary>Tab-separated values (IANA <c>text/tab-separated-values</c>): quotes are data.</summary>
    Tsv,
    /// <summary>TOML 1.1.</summary>
    Toml,
    /// <summary>Excel workbook (XLSX, XLSM, XLTX, XLTM): needs <c>ExcelDataFormats.Provider</c> from OfficeIMO.Data.Conversions.Excel.</summary>
    Xlsx,
    /// <summary>Excel binary workbook (XLSB): needs <c>ExcelDataFormats.Provider</c> from OfficeIMO.Data.Conversions.Excel.</summary>
    Xlsb,
    /// <summary>Excel 97-2003 workbook (XLS): needs <c>ExcelDataFormats.Provider</c> from OfficeIMO.Data.Conversions.Excel.</summary>
    Xls,
    /// <summary>OpenDocument spreadsheet (ODS): needs <c>OdsDataFormats.Provider</c> from OfficeIMO.Excel.OpenDocument.</summary>
    Ods
}

internal static class DataFormats {
    public static string Name(DataFormat format) => format switch {
        DataFormat.Json => "JSON",
        DataFormat.JsonLines => "JSON Lines",
        DataFormat.Yaml => "YAML",
        DataFormat.Xml => "XML",
        DataFormat.Csv => "CSV",
        DataFormat.Tsv => "TSV",
        DataFormat.Toml => "TOML",
        DataFormat.Xlsx => "Excel",
        DataFormat.Xlsb => "Excel (XLSB)",
        DataFormat.Xls => "Excel 97-2003",
        DataFormat.Ods => "OpenDocument Spreadsheet",
        _ => format.ToString()
    };

    /// <summary>The name providers use for a workbook format.</summary>
    public static string Id(DataFormat format) => format switch {
        DataFormat.Xlsx => "xlsx",
        DataFormat.Xlsb => "xlsb",
        DataFormat.Xls => "xls",
        DataFormat.Ods => "ods",
        _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Only workbook formats come from providers.")
    };

    /// <summary>The package and provider that read and write a workbook format.</summary>
    public static string ProviderHint(DataFormat format) => format == DataFormat.Ods
        ? "OfficeIMO.Excel.OpenDocument: add OdsDataFormats.Provider to DataConversionOptions.Formats"
        : "OfficeIMO.Data.Conversions.Excel: add ExcelDataFormats.Provider to DataConversionOptions.Formats";

    public static DataFormat? FromExtension(string? path) => Path.GetExtension(path)?.ToLowerInvariant() switch {
        ".json" => DataFormat.Json,
        ".jsonl" or ".ndjson" => DataFormat.JsonLines,
        ".yaml" or ".yml" => DataFormat.Yaml,
        ".xml" => DataFormat.Xml,
        ".csv" => DataFormat.Csv,
        ".tsv" or ".tab" => DataFormat.Tsv,
        ".toml" => DataFormat.Toml,
        ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlam" => DataFormat.Xlsx,
        ".xlsb" => DataFormat.Xlsb,
        ".xls" => DataFormat.Xls,
        ".ods" => DataFormat.Ods,
        _ => null
    };

    public static bool IsTable(DataFormat format) => format is DataFormat.Csv or DataFormat.Tsv;

    public static bool IsWorkbook(DataFormat format) => format is DataFormat.Xlsx or DataFormat.Xlsb or DataFormat.Xls or DataFormat.Ods;
}
