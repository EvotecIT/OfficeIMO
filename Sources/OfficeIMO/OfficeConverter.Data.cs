using OfficeIMO.Data.Conversions;

namespace OfficeIMO;

public static partial class OfficeConverter {
    // Structured-data routes from the capability catalog, executed by OfficeIMO.Data.Conversions and its Excel adapter.
    private static IEnumerable<string> DataRouteIds => OfficeConversionCapabilityCatalog.All
        .Where(route => route.PackageId is "OfficeIMO.Data.Conversions" or "OfficeIMO.Data.Conversions.Excel")
        .Select(route => route.Id);

    private static bool IsDataRoute(string id) => DataRouteIds.Contains(id, StringComparer.OrdinalIgnoreCase);

    private static OfficeConversionReport ConvertData(string id, Stream input, Stream output, OfficeConversionOptions settings, CancellationToken token) {
        int dash = id.IndexOf('-');
        DataConversionOptions options = settings.Data?.Clone() ?? new DataConversionOptions();
        if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
        if (options.CsvWriter == null && settings.CsvSave != null) {
            options.CsvWriter = settings.CsvSave.Clone();
            options.Culture ??= settings.CsvSave.Culture;
        }
        ApplyDataCulture(options, id.Substring(0, dash), id.Substring(dash + 1), settings.Culture);
        if (!options.Formats.Contains(ExcelDataFormats.Provider)) options.Formats.Add(ExcelDataFormats.Provider);
        options = DataConversionOptions.ForInput(options, settings.SourceName)!;
        return DataConversion.Convert(input, DataFormat(id.Substring(0, dash))!.Value, output, DataFormat(id.Substring(dash + 1))!.Value, options, token);
    }

    private static Data.Conversions.DataFormat? DataFormat(string id) => id switch {
        "json" or "json5" => Data.Conversions.DataFormat.Json,
        "jsonl" => Data.Conversions.DataFormat.JsonLines,
        "yaml" => Data.Conversions.DataFormat.Yaml,
        "xml" => Data.Conversions.DataFormat.Xml,
        "csv" => Data.Conversions.DataFormat.Csv,
        "tsv" => Data.Conversions.DataFormat.Tsv,
        "toml" => Data.Conversions.DataFormat.Toml,
        "xlsx" => Data.Conversions.DataFormat.Xlsx,
        "xlsb" => Data.Conversions.DataFormat.Xlsb,
        "xls" => Data.Conversions.DataFormat.Xls,
        _ => null
    };
}
