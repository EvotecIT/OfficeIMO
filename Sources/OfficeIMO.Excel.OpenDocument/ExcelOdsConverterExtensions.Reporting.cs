using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private static void AddConverted(OdfConversionReport report, string feature, int count) {
        if (count > 0) report.Add(feature, OdfConversionMappingStatus.Converted, count);
    }

    private static void AddUnsupported(OdfConversionReport report, string feature, int count, string? message) {
        if (count > 0) report.Add(feature, OdfConversionMappingStatus.Unsupported, count, message);
    }

    /// <summary>Reports worksheet words that the ODS spreadsheet model has no place for.</summary>
    private static void ReportTextOutsideCells(ExcelSheet sheet, OdfConversionReport report) {
        AddUnsupported(report, "drawing-objects", sheet.GetShapeTexts().Count(),
            "The text of shapes, text boxes and SmartArt on worksheet '" + sheet.Name + "' is not carried into the ODS file.");
        AddUnsupported(report, "headers-footers", sheet.GetHeaderFooterTexts().Count(),
            "The header and footer text of worksheet '" + sheet.Name + "' is not carried into the ODS file.");
        AddUnsupported(report, "form-controls", sheet.CountFormControls(),
            "Form and ActiveX controls on worksheet '" + sheet.Name + "', including their captions, are not carried into the ODS file.");
    }

    private static void AddUnmappedOdfFindings(OdfFeatureReport features, OdfConversionReport report,
        int formulas, int validations, int hyperlinks, int annotations, int namedRanges,
        int conditionalStyleMaps, int convertedEmbeddedObjects = 0, int convertedDataPilots = 0, int convertedHeaderFields = 0) {
        foreach (OdfFeatureDiagnostic diagnostic in features.Diagnostics) {
            report.Add("source-inspection", OdfConversionMappingStatus.Unsupported, 1,
                diagnostic.Code + " in " + diagnostic.PartPath + ": " + diagnostic.Message);
        }
        int remainingFormulas = formulas, remainingValidations = validations, remainingHyperlinks = hyperlinks;
        int remainingAnnotations = annotations, remainingNamedRanges = namedRanges;
        int remainingConditionalStyleMaps = conditionalStyleMaps;
        int remainingEmbeddedObjects = convertedEmbeddedObjects;
        int remainingDataPilots = convertedDataPilots;
        int remainingHeaderFields = convertedHeaderFields;
        foreach (OdfFeatureFinding finding in features.Findings) {
            int handled = 0;
            if (finding.Name == "spreadsheet-formulas") handled = Consume(ref remainingFormulas, finding.Count);
            else if (finding.Name == "spreadsheet-validations") handled = Consume(ref remainingValidations, finding.Count);
            else if (finding.Name == "external-links") handled = Consume(ref remainingHyperlinks, finding.Count);
            else if (finding.Name == "annotations") handled = Consume(ref remainingAnnotations, finding.Count);
            else if (finding.Name == "spreadsheet-named-ranges") handled = Consume(ref remainingNamedRanges, finding.Count);
            else if (finding.Name == "conditional-style-maps") handled = Consume(ref remainingConditionalStyleMaps, finding.Count);
            else if (finding.Name == "spreadsheet-data-pilot-tables" && finding.PartPath == "content.xml")
                handled = Consume(ref remainingDataPilots, finding.Count);
            else if (finding.Name == "text-fields" && finding.PartPath == "styles.xml")
                handled = Consume(ref remainingHeaderFields, finding.Count);
            else if (finding.Name == "embedded-objects" && finding.PartPath == "content.xml")
                handled = Consume(ref remainingEmbeddedObjects, finding.Count);
            int remaining = Math.Max(0, finding.Count - handled);
            if (remaining > 0) report.Add("source-" + finding.Name, OdfConversionMappingStatus.Unsupported, remaining,
                "The source feature is not represented by the XLSX conversion surface.");
        }
    }

    private static int Consume(ref int available, int requested) {
        int consumed = Math.Min(available, requested);
        available -= consumed;
        return consumed;
    }
}
