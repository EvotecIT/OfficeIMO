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
            load.MaxInputBytes = Math.Min(load.MaxInputBytes, options.MaxInputBytes);
            load.MaxXmlCharacters = Math.Min(load.MaxXmlCharacters, options.MaxXmlCharactersInPart);
            bool failOnLoss = options.LossPolicy == OfficeLossPolicy.Fail;
            T Strict<T>(T value) where T : OfficeOutputOptions {
                if (failOnLoss) value.LossPolicy = OfficeLossPolicy.Fail;
                return value;
            }
            switch (Id) {
                case "docx-odt": {
                    WordOdtExportOptions word = Strict(settings.WordOdt ?? new());
                    WordLoadOptions reading = OfficeConverter.WordInputOptions(options);
                    using WordDocument document = await WordDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
                    return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                        async () => await SaveOpenDocumentAsync(await document.ToOdtAsync(word, token).ConfigureAwait(false), output,
                            OfficeConversionOutput.WithinLimit(settings.OpenDocumentSave?.Clone() ?? new(), word), options.LossPolicy == OfficeLossPolicy.Fail, token).ConfigureAwait(false), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                case "xlsx-ods": {
                    ExcelOdsExportOptions excel = Strict(settings.ExcelOds ?? new());
                    ExcelLoadOptions reading = OfficeConverter.ExcelInputOptions(options);
                    using ExcelDocument document = await ExcelDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
                    return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                        async () => await SaveOpenDocumentAsync(await document.ToOdsAsync(excel, token).ConfigureAwait(false), output,
                            OfficeConversionOutput.WithinLimit(settings.OpenDocumentSave?.Clone() ?? new(), excel), options.LossPolicy == OfficeLossPolicy.Fail, token).ConfigureAwait(false), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                case "pptx-odp": {
                    PowerPointOdpExportOptions powerPoint = Strict(settings.PowerPointOdp ?? new());
                    PowerPointLoadOptions reading = OfficeConverter.PowerPointInputOptions(options);
                    using PowerPointDocument document = await PowerPointDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
                    return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                        async () => await SaveOpenDocumentAsync(await document.ToOdpAsync(powerPoint, token).ConfigureAwait(false), output,
                            OfficeConversionOutput.WithinLimit(settings.OpenDocumentSave?.Clone() ?? new(), powerPoint), options.LossPolicy == OfficeLossPolicy.Fail, token).ConfigureAwait(false), options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                case "odt-docx": {
                    OdtWordExportOptions word = Strict(settings.OdtWord ?? new());
                    using OdtDocument document = await OdtDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    return await SaveModelAsync(await document.ToWordAsync(word, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, new WordSaveOptions { MaxOutputBytes = word.MaxOutputBytes }, token), token).ConfigureAwait(false);
                }
                case "ods-xlsx": {
                    OdsExcelExportOptions excel = Strict(settings.OdsExcel ?? new());
                    using OdsDocument document = await OdsDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    return await SaveModelAsync(await document.ToExcelAsync(excel, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, new ExcelSaveOptions { MaxOutputBytes = excel.MaxOutputBytes }, token), token).ConfigureAwait(false);
                }
                case "odp-pptx": {
                    OdpPowerPointExportOptions powerPoint = Strict(settings.OdpPowerPoint ?? new());
                    using OdpDocument document = await OdpDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    return await SaveModelAsync(await document.ToPowerPointAsync(powerPoint, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, new PowerPointSaveOptions { MaxOutputBytes = powerPoint.MaxOutputBytes }, token), token).ConfigureAwait(false);
                }
                case "odt-pdf": {
                    using OdtDocument document = await OdtDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    OdtPdfExportOptions pdf = settings.OdtPdf ?? new(); if (options.LossPolicy == OfficeLossPolicy.Fail) pdf.LossPolicy = OfficeLossPolicy.Fail;
                    return await document.SaveAsPdfAsync(output, pdf, token).ConfigureAwait(false);
                }
                case "ods-pdf": {
                    using OdsDocument document = await OdsDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    OdsPdfExportOptions pdf = settings.OdsPdf ?? new(); pdf.Culture ??= options.Culture; if (options.LossPolicy == OfficeLossPolicy.Fail) pdf.LossPolicy = OfficeLossPolicy.Fail;
                    return await document.SaveAsPdfAsync(output, pdf, token).ConfigureAwait(false);
                }
                default: {
                    using OdpDocument document = await OdpDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                    OdpPdfExportOptions pdf = settings.OdpPdf ?? new(); pdf.Culture ??= options.Culture; if (options.LossPolicy == OfficeLossPolicy.Fail) pdf.LossPolicy = OfficeLossPolicy.Fail;
                    return await document.SaveAsPdfAsync(output, pdf, token).ConfigureAwait(false);
                }
            }
        }

        private static async Task<OfficeConversionReport> SaveOpenDocumentAsync<T>(OfficeConversionResult<T> converted,
            Stream output, OdfSaveOptions? options, bool failOnLoss, CancellationToken token) where T : OdfDocument {
            using T document = converted.Value;
            OdfSaveReport? saved = null;
            await OfficeConversionFailures.RunAsync(converted.Report, async () => {
                saved = await document.SaveAsync(output, options, token).ConfigureAwait(false);
            }).ConfigureAwait(false);
            OfficeConversionReport report = Combine(converted.Report, saved!);
            if (failOnLoss) report.ThrowIfLoss();
            return report;
        }
    }
}
