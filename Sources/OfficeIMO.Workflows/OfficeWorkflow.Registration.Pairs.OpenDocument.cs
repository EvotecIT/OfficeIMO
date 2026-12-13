using OfficeIMO.Core.Internal;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odp.Pdf;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        private async Task<OfficeConversionReport> ConvertOpenDocumentAsync(Stream input, Stream output, OfficeConversionOptions options,
            OfficeWorkflowRouteOptions settings, CancellationToken token) {
            OdfLoadOptions load = settings.OpenDocumentLoad ?? new();
            load.Password ??= options.SourcePassword;
            load.MaxPackageBytes = Math.Min(load.MaxPackageBytes, options.MaxInputBytes);
            load.MaxXmlCharacters = Math.Min(load.MaxXmlCharacters, options.MaxXmlCharactersInPart);
            WordOpenDocumentConversionOptions word = settings.WordOpenDocument ?? new();
            ExcelOpenDocumentConversionOptions excel = settings.ExcelOpenDocument ?? new();
            PowerPointOpenDocumentConversionOptions powerPoint = settings.PowerPointOpenDocument ?? new();
            if (options.LossPolicy == OfficeLossPolicy.Fail) {
                word.LossPolicy = OfficeLossPolicy.Fail;
                excel.LossPolicy = OfficeLossPolicy.Fail;
                powerPoint.LossPolicy = OfficeLossPolicy.Fail;
            }
            string? sourceExtension = Path.GetExtension(options.SourceName)?.ToLowerInvariant();
            switch (Id) {
                case "docx-odt": {
                    WordLoadOptions reading = OfficeConverter.WordInputOptions(options);
                    using WordDocument document = await WordDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
                    return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                        async () => await SaveOpenDocumentAsync(await document.ToOpenDocumentAsync(word, token).ConfigureAwait(false), output,
                            OfficeConversionOutput.WithinLimit(settings.OpenDocumentSave?.Clone() ?? new(), word), options.LossPolicy == OfficeLossPolicy.Fail, token).ConfigureAwait(false), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                case "xlsx-ods": {
                    ExcelLoadOptions reading = OfficeConverter.ExcelInputOptions(options);
                    using ExcelDocument document = await ExcelDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
                    return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                        async () => await SaveOpenDocumentAsync(await document.ToOpenDocumentAsync(excel, token).ConfigureAwait(false), output,
                            OfficeConversionOutput.WithinLimit(settings.OpenDocumentSave?.Clone() ?? new(), excel), options.LossPolicy == OfficeLossPolicy.Fail, token).ConfigureAwait(false), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                case "pptx-odp": {
                    PowerPointLoadOptions reading = OfficeConverter.PowerPointInputOptions(options);
                    using PowerPointDocument document = await PowerPointDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
                    return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                        async () => await SaveOpenDocumentAsync(await document.ToOpenDocumentAsync(powerPoint, token).ConfigureAwait(false), output,
                            OfficeConversionOutput.WithinLimit(settings.OpenDocumentSave?.Clone() ?? new(), powerPoint), options.LossPolicy == OfficeLossPolicy.Fail, token).ConfigureAwait(false), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                case "odt-docx": {
                    using OdtDocument document = sourceExtension == ".fodt"
                        ? OdtDocument.LoadFlatXml(input, load)
                        : await OdtDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    return await SaveModelAsync(await document.ToWordAsync(word, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, new WordSaveOptions { MaxOutputBytes = word.MaxOutputBytes }, token), token).ConfigureAwait(false);
                }
                case "ods-xlsx": {
                    using OdsDocument document = sourceExtension == ".fods"
                        ? OdsDocument.LoadFlatXml(input, load)
                        : await OdsDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    return await SaveModelAsync(await document.ToExcelAsync(excel, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, new ExcelSaveOptions { MaxOutputBytes = excel.MaxOutputBytes }, token), token).ConfigureAwait(false);
                }
                case "odp-pptx": {
                    using OdpPresentation document = sourceExtension == ".fodp"
                        ? OdpPresentation.LoadFlatXml(input, load)
                        : await OdpPresentation.LoadAsync(input, load, token).ConfigureAwait(false);
                    return await SaveModelAsync(await document.ToPowerPointAsync(powerPoint, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, new PowerPointSaveOptions { MaxOutputBytes = powerPoint.MaxOutputBytes }, token), token).ConfigureAwait(false);
                }
                case "odt-pdf": {
                    using OdtDocument document = sourceExtension == ".fodt"
                        ? OdtDocument.LoadFlatXml(input, load)
                        : await OdtDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    OdtPdfExportOptions pdf = settings.OdtPdf ?? new(); if (options.LossPolicy == OfficeLossPolicy.Fail) pdf.LossPolicy = OfficeLossPolicy.Fail;
                    return await document.SaveAsPdfAsync(output, pdf, token).ConfigureAwait(false);
                }
                case "ods-pdf": {
                    using OdsDocument document = sourceExtension == ".fods"
                        ? OdsDocument.LoadFlatXml(input, load)
                        : await OdsDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    OdsPdfExportOptions pdf = settings.OdsPdf ?? new(); if (options.LossPolicy == OfficeLossPolicy.Fail) pdf.LossPolicy = OfficeLossPolicy.Fail;
                    return await document.SaveAsPdfAsync(output, pdf, token).ConfigureAwait(false);
                }
                default: {
                    using OdpPresentation document = sourceExtension == ".fodp"
                        ? OdpPresentation.LoadFlatXml(input, load)
                        : await OdpPresentation.LoadAsync(input, load, token).ConfigureAwait(false);
                    OdpPdfExportOptions pdf = settings.OdpPdf ?? new(); if (options.LossPolicy == OfficeLossPolicy.Fail) pdf.LossPolicy = OfficeLossPolicy.Fail;
                    return await document.SaveAsPdfAsync(output, pdf, token).ConfigureAwait(false);
                }
            }
        }

        private static async Task<OfficeConversionReport> SaveOpenDocumentAsync<T>(OfficeConversionResult<T> converted,
            Stream output, OdfSaveOptions? options, bool failOnLoss, CancellationToken token) where T : OdfDocument {
            using T document = converted.Value;
            OdfSaveResult? saved = null;
            await OfficeConversionFailures.RunAsync(converted.Report, async () => {
                saved = await document.SaveAsync(output, options, token).ConfigureAwait(false);
            }).ConfigureAwait(false);
            OfficeConversionReport report = Combine(converted.Report, saved!.Report);
            if (failOnLoss) report.ThrowIfLoss();
            return report;
        }
    }
}
