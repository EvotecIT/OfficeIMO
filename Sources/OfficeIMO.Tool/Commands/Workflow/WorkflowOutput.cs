using System.Globalization;
using System.Text;
using System.Text.Json;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands.Workflow;

/// <summary>JSON and text results for the workflow commands.</summary>
internal static class WorkflowOutput {
    internal const string ExportPagesSchema = "officeimo.workflow.export-pages.v1";
    internal const string AssembleSchema = "officeimo.workflow.assemble.v1";
    internal const string PrintPlanSchema = "officeimo.workflow.print-plan.v1";
    internal const string CompareSchema = "officeimo.workflow.compare.v1";
    internal const string OptimizeImagesSchema = "officeimo.workflow.optimize-images.v1";
    internal const string PrintersSchema = "officeimo.workflow.printers.v1";
    internal const string PaperSourcesSchema = "officeimo.workflow.paper-sources.v1";
    internal const string PrinterCapabilitiesSchema = "officeimo.workflow.printer-capabilities.v1";
    internal const string PrintJobSchema = "officeimo.workflow.print-job.v1";
    internal const string PrinterStatusSchema = "officeimo.workflow.printer-status.v1";
    internal const string PrintSchema = "officeimo.workflow.print.v2";

    /// <summary>Reads a --format value; <paramref name="otherUse"/> names the option for a non-output value, if any.</summary>
    internal static bool ParseJson(string value, string? otherUse = null) => value.ToLowerInvariant() switch {
        "json" => true,
        "text" => false,
        _ => throw new WorkflowUsageException(otherUse == null
            ? "--format must be json or text."
            : "--format selects json or text output. Use " + otherUse + " " + value + " instead.")
    };

    internal static async Task WriteCompareAsync(TextWriter output, OfficeWorkflowResult result, string inputPath, string comparisonPath, bool json) {
        if (!json) {
            if (!result.Succeeded) return;
            await output.WriteLineAsync(result.OutputPath).ConfigureAwait(false);
            await output.WriteLineAsync(result.Summary).ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            WriteStatus(writer, CompareSchema, result.Status, result.FailureKind, result.Summary);
            writer.WriteString("inputPath", inputPath);
            writer.WriteString("comparisonPath", comparisonPath);
            writer.WriteString("outputPath", result.OutputPath);
            writer.WriteNumber("inputBytes", result.InputBytes);
            writer.WriteNumber("outputBytes", result.OutputBytes);
            writer.WriteString("outputSha256", result.OutputSha256);
            WriteDiagnostics(writer, result.Diagnostics);
        }).ConfigureAwait(false);
    }

    internal static async Task WriteOptimizeImagesAsync(TextWriter output, TextWriter error, IReadOnlyList<OfficeWorkflowResult> results, bool analyze, bool json) {
        if (!json) {
            foreach (OfficeWorkflowResult result in results) {
                await output.WriteLineAsync((result.OutputPath ?? result.RequestId) + ": " + result.Summary).ConfigureAwait(false);
                foreach (OfficeDiagnostic diagnostic in result.Diagnostics)
                    await (result.Succeeded ? output : error).WriteLineAsync(diagnostic.Code + ": " + diagnostic.Message).ConfigureAwait(false);
            }
            return;
        }
        foreach (OfficeWorkflowResult result in results.Where(static result => !result.Succeeded))
            foreach (OfficeDiagnostic diagnostic in result.Diagnostics)
                await error.WriteLineAsync(result.RequestId + ": " + diagnostic.Code + ": " + diagnostic.Message).ConfigureAwait(false);
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", OptimizeImagesSchema);
            writer.WriteString("mode", analyze ? "analyze" : "optimize");
            writer.WriteBoolean("succeeded", results.All(static result => result.Succeeded));
            writer.WriteNumber("fileCount", results.Count);
            writer.WriteStartArray("files");
            foreach (OfficeWorkflowResult result in results) {
                writer.WriteStartObject();
                writer.WriteString("inputPath", result.RequestId);
                writer.WriteString("outputPath", result.OutputPath);
                writer.WriteString("status", result.Status.ToString());
                writer.WriteString("failureKind", result.FailureKind.ToString());
                writer.WriteBoolean("succeeded", result.Succeeded);
                writer.WriteString("summary", result.Summary);
                writer.WriteNumber("inputBytes", result.InputBytes);
                writer.WriteNumber("outputBytes", result.OutputBytes);
                WriteDiagnostics(writer, result.Diagnostics);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    internal static async Task WritePrintersAsync(TextWriter output, IReadOnlyList<PrinterInfo> printers, bool json) {
        if (!json) {
            foreach (PrinterInfo queue in printers)
                await output.WriteLineAsync(queue.Name + (queue.IsDefault ? " (default)" : "") + (queue.RequiresOutputFile ? " (file printer)" : "")).ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PrintersSchema);
            writer.WriteStartArray("printers");
            foreach (PrinterInfo queue in printers) {
                writer.WriteStartObject();
                writer.WriteString("name", queue.Name);
                writer.WriteBoolean("isDefault", queue.IsDefault);
                writer.WriteBoolean("requiresOutputFile", queue.RequiresOutputFile);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    internal static async Task WritePaperSourcesAsync(TextWriter output, string printer, IReadOnlyList<PrinterPaperSource> sources, bool json) {
        if (!json) {
            foreach (PrinterPaperSource source in sources)
                await output.WriteLineAsync(source.Id + ": " + source.Name).ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PaperSourcesSchema);
            writer.WriteString("printer", printer);
            writer.WriteStartArray("paperSources");
            foreach (PrinterPaperSource source in sources) {
                writer.WriteStartObject();
                writer.WriteString("id", source.Id);
                writer.WriteString("name", source.Name);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    internal static async Task WritePrinterCapabilitiesAsync(TextWriter output, PrinterCapabilities capabilities, bool json) {
        if (!json) {
            static string State(bool? value) => value switch { true => "yes", false => "no", _ => "unknown" };
            await output.WriteLineAsync("Printer: " + capabilities.PrinterName).ConfigureAwait(false);
            await output.WriteLineAsync("Default media: " + (capabilities.DefaultMedia?.Name ?? "unknown")).ConfigureAwait(false);
            foreach (PrinterMedia media in capabilities.Media) {
                string size = media.Size is { } paper
                    ? " (" + paper.Width.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) + " x " + paper.Height.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) + " pt)"
                    : string.Empty;
                await output.WriteLineAsync("Media: " + media.Id + ": " + media.Name + size).ConfigureAwait(false);
            }
            foreach (PrinterPaperSource source in capabilities.PaperSources)
                await output.WriteLineAsync("Paper source: " + source.Id + ": " + source.Name).ConfigureAwait(false);
            await output.WriteLineAsync("Duplex: " + State(capabilities.SupportsDuplex)).ConfigureAwait(false);
            await output.WriteLineAsync("Color: " + State(capabilities.SupportsColor)).ConfigureAwait(false);
            await output.WriteLineAsync("Collation: " + State(capabilities.SupportsCollation)).ConfigureAwait(false);
            await output.WriteLineAsync("Maximum copies: " + (capabilities.MaximumCopies?.ToString(CultureInfo.InvariantCulture) ?? "unknown")).ConfigureAwait(false);
            if (capabilities.Resolutions.Count > 0)
                await output.WriteLineAsync("Resolutions: " + string.Join(", ", capabilities.Resolutions)).ConfigureAwait(false);
            if (capabilities.Finishings.Count > 0)
                await output.WriteLineAsync("Finishings: " + string.Join(", ", capabilities.Finishings.Select(Kebab))).ConfigureAwait(false);
            if (capabilities.Qualities.Count > 0)
                await output.WriteLineAsync("Quality: " + string.Join(", ", capabilities.Qualities.Select(Kebab))).ConfigureAwait(false);
            foreach (PrinterMediaType type in capabilities.MediaTypes)
                await output.WriteLineAsync("Media type: " + type.Id + ": " + type.Name).ConfigureAwait(false);
            foreach (PrinterCustomMediaRange range in capabilities.CustomMediaRanges)
                await output.WriteLineAsync((range.IsRoll ? "Roll media: " : "Custom size: ") + Points(range.Minimum) + " to " + Points(range.Maximum)).ConfigureAwait(false);
            await output.WriteLineAsync("Borderless: " + State(capabilities.SupportsBorderless)).ConfigureAwait(false);
            if (capabilities.DocumentFormats.Count > 0)
                await output.WriteLineAsync("Document formats: " + string.Join(", ", capabilities.DocumentFormats)).ConfigureAwait(false);
            return;
        }
        static void Media(Utf8JsonWriter writer, PrinterMedia media) {
            writer.WriteString("id", media.Id);
            writer.WriteString("name", media.Name);
            if (media.Size is { } paper) {
                writer.WriteNumber("widthPoints", Math.Round(paper.Width.ToPoints(), 2));
                writer.WriteNumber("heightPoints", Math.Round(paper.Height.ToPoints(), 2));
            }
        }
        static void Optional(Utf8JsonWriter writer, string name, bool? value) {
            if (value is bool known) writer.WriteBoolean(name, known);
            else writer.WriteNull(name);
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PrinterCapabilitiesSchema);
            writer.WriteString("printer", capabilities.PrinterName);
            if (capabilities.DefaultMedia is { } defaultMedia) {
                writer.WriteStartObject("defaultMedia");
                Media(writer, defaultMedia);
                writer.WriteEndObject();
            } else {
                writer.WriteNull("defaultMedia");
            }
            writer.WriteStartArray("media");
            foreach (PrinterMedia media in capabilities.Media) {
                writer.WriteStartObject();
                Media(writer, media);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteStartArray("paperSources");
            foreach (PrinterPaperSource source in capabilities.PaperSources) {
                writer.WriteStartObject();
                writer.WriteString("id", source.Id);
                writer.WriteString("name", source.Name);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            Optional(writer, "supportsDuplex", capabilities.SupportsDuplex);
            Optional(writer, "supportsColor", capabilities.SupportsColor);
            Optional(writer, "supportsCollation", capabilities.SupportsCollation);
            if (capabilities.MaximumCopies is int copies) writer.WriteNumber("maximumCopies", copies);
            else writer.WriteNull("maximumCopies");
            writer.WriteStartArray("resolutions");
            foreach (PrinterDpi resolution in capabilities.Resolutions) {
                writer.WriteStartObject();
                writer.WriteNumber("horizontalDpi", resolution.HorizontalDpi);
                writer.WriteNumber("verticalDpi", resolution.VerticalDpi);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteStartArray("finishings");
            foreach (PrintFinishing finishing in capabilities.Finishings) writer.WriteStringValue(Kebab(finishing));
            writer.WriteEndArray();
            writer.WriteStartArray("qualities");
            foreach (PrintQuality quality in capabilities.Qualities) writer.WriteStringValue(Kebab(quality));
            writer.WriteEndArray();
            writer.WriteStartArray("mediaTypes");
            foreach (PrinterMediaType type in capabilities.MediaTypes) {
                writer.WriteStartObject();
                writer.WriteString("id", type.Id);
                writer.WriteString("name", type.Name);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            writer.WriteStartArray("customMediaRanges");
            foreach (PrinterCustomMediaRange range in capabilities.CustomMediaRanges) {
                writer.WriteStartObject();
                writer.WriteNumber("minimumWidthPoints", Math.Round(range.Minimum.Width.ToPoints(), 2));
                writer.WriteNumber("minimumHeightPoints", Math.Round(range.Minimum.Height.ToPoints(), 2));
                writer.WriteNumber("maximumWidthPoints", Math.Round(range.Maximum.Width.ToPoints(), 2));
                writer.WriteNumber("maximumHeightPoints", Math.Round(range.Maximum.Height.ToPoints(), 2));
                writer.WriteBoolean("isRoll", range.IsRoll);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            Optional(writer, "supportsBorderless", capabilities.SupportsBorderless);
            writer.WriteStartArray("documentFormats");
            foreach (string format in capabilities.DocumentFormats) writer.WriteStringValue(format);
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    internal static async Task WritePrinterStatusAsync(TextWriter output, PrinterStatus status, bool json) {
        if (!json) {
            await output.WriteLineAsync(status.PrinterName + ": " + status.State
                + (status.StateReasons.Count > 0 ? " (" + string.Join(", ", status.StateReasons) + ")" : "")
                + (string.IsNullOrEmpty(status.StateMessage) ? "" : ": " + status.StateMessage)
                + (status.IsAcceptingJobs == false ? "; not accepting jobs" : "")).ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PrinterStatusSchema);
            writer.WriteString("printer", status.PrinterName);
            writer.WriteString("state", status.State.ToString());
            writer.WriteStartArray("stateReasons");
            foreach (string reason in status.StateReasons) writer.WriteStringValue(reason);
            writer.WriteEndArray();
            writer.WriteString("stateMessage", status.StateMessage);
            if (status.IsAcceptingJobs is bool accepting) writer.WriteBoolean("isAcceptingJobs", accepting);
            else writer.WriteNull("isAcceptingJobs");
        }).ConfigureAwait(false);
    }

    /// <summary>An enum name the way the command line spells it: StapleTopLeft becomes staple-top-left.</summary>
    internal static string Kebab<T>(T value) where T : struct, Enum {
        string name = value.ToString();
        var text = new System.Text.StringBuilder(name.Length + 4);
        for (int index = 0; index < name.Length; index++) {
            if (char.IsUpper(name[index]) && index > 0) text.Append('-');
            text.Append(char.ToLowerInvariant(name[index]));
        }
        return text.ToString();
    }

    private static string Points(OfficeIMO.Pdf.PdfPageSize size) =>
        size.Width.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) + " x " + size.Height.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) + " pt";

    internal static async Task WritePrintJobAsync(TextWriter output, PrintJobStatus status, bool json) {
        if (!json) {
            await output.WriteLineAsync("Job " + status.JobId + " on " + status.PrinterName + ": " + status.State
                + (status.StateReasons.Count > 0 ? " (" + string.Join(", ", status.StateReasons) + ")" : "")
                + (string.IsNullOrEmpty(status.StateMessage) ? "" : ": " + status.StateMessage)).ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PrintJobSchema);
            writer.WriteString("printer", status.PrinterName);
            writer.WriteString("jobId", status.JobId);
            writer.WriteString("state", status.State.ToString());
            writer.WriteBoolean("isTerminal", status.IsTerminal);
            writer.WriteStartArray("stateReasons");
            foreach (string reason in status.StateReasons) writer.WriteStringValue(reason);
            writer.WriteEndArray();
            writer.WriteString("stateMessage", status.StateMessage);
        }).ConfigureAwait(false);
    }

    internal static async Task WritePreflightAsync(TextWriter output, PrintPreflight check, bool json) {
        if (!json) {
            await output.WriteLineAsync($"{check.Destination} ({check.Validation}), can submit: {check.CanSubmit}, sheets: {check.TotalPhysicalSheets?.ToString(CultureInfo.InvariantCulture) ?? "unknown"}").ConfigureAwait(false);
            foreach (var setting in check.Settings)
                await output.WriteLineAsync($"{setting.Attribute ?? Kebab(setting.Kind)}: {setting.Requested} -> {setting.Effective ?? "unknown"}{(setting.IsIgnored ? " (ignored)" : "")}").ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", "officeimo.workflow.print-preflight.v1");
            writer.WriteString("destination", check.Destination);
            writer.WriteString("validation", check.Validation.ToString());
            writer.WriteBoolean("canSubmit", check.CanSubmit);
            writer.WriteNumber("selectedPages", check.SelectedPages);
            writer.WriteNumber("printedSides", check.PrintedSides);
            writer.WriteNumber("copies", check.Copies);
            if (check.TotalPhysicalSheets is long count) writer.WriteNumber("totalPhysicalSheets", count);
            else writer.WriteNull("totalPhysicalSheets");
            if (check.PhysicalSheets is int sheets) writer.WriteNumber("physicalSheets", sheets);
            else writer.WriteNull("physicalSheets");
            if (check.BlankBacks is int backs) writer.WriteNumber("blankBacks", backs);
            else writer.WriteNull("blankBacks");
            if (check.PrintableArea is { } area) {
                writer.WriteStartObject("printableAreaPoints");
                writer.WriteNumber("left", area.Left);
                writer.WriteNumber("top", area.Top);
                writer.WriteNumber("width", area.Width);
                writer.WriteNumber("height", area.Height);
                writer.WriteEndObject();
            } else writer.WriteNull("printableAreaPoints");
            writer.WriteStartArray("settings");
            foreach (PrintSetting setting in check.Settings) WriteSetting(writer, setting);
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    internal static async Task WritePrintAsync(TextWriter output, PrintSubmission receipt, string inputPath, bool json) {
        if (!json) {
            await output.WriteLineAsync("Queue accepted: " + receipt.PrinterName + "; job " + (receipt.JobId ?? "unknown") + ". Physical delivery is unconfirmed.").ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PrintSchema);
            writer.WriteString("inputPath", inputPath);
            writer.WriteString("printer", receipt.PrinterName);
            writer.WriteString("jobId", receipt.JobId);
            writer.WriteNumber("sheetCount", receipt.SheetCount);
            writer.WriteString("deliveryFormat", Kebab(receipt.DeliveryFormat));
            writer.WriteNumber("copies", receipt.Copies);
            writer.WriteString("outputFilePath", receipt.OutputFilePath);
            writer.WriteStartArray("ignoredSettings");
            foreach (PrintSetting setting in receipt.IgnoredSettings) WriteSetting(writer, setting);
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    private static void WriteSetting(Utf8JsonWriter writer, PrintSetting setting) {
        writer.WriteStartObject();
        writer.WriteString("setting", Kebab(setting.Kind));
        writer.WriteString("requested", setting.Requested);
        writer.WriteString("effective", setting.Effective);
        writer.WriteBoolean("ignored", setting.IsIgnored);
        writer.WriteString("attribute", setting.Attribute);
        writer.WriteEndObject();
    }

    internal static async Task WriteExportPagesAsync(TextWriter output, PdfPageImageExportResult result, string inputPath, bool json) {
        if (!json) {
            if (!result.Succeeded) return;
            await output.WriteLineAsync(result.OutputDirectory).ConfigureAwait(false);
            await output.WriteLineAsync(Count(result.Files.Count) + " page image(s), " + Count(result.OutputBytes) + " bytes").ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            WriteStatus(writer, ExportPagesSchema, result.Status, result.FailureKind, result.Summary);
            writer.WriteString("inputPath", inputPath);
            writer.WriteString("outputDirectory", result.OutputDirectory);
            writer.WriteNumber("fileCount", result.Files.Count);
            writer.WriteNumber("inputBytes", result.InputBytes);
            writer.WriteNumber("outputBytes", result.OutputBytes);
            writer.WriteStartArray("files");
            foreach (PdfPageImageFile file in result.Files) {
                writer.WriteStartObject();
                writer.WriteNumber("pageNumber", file.PageNumber);
                writer.WriteString("path", file.Path);
                writer.WriteString("format", file.Format.ToString().ToLowerInvariant());
                writer.WriteNumber("width", file.Width);
                writer.WriteNumber("height", file.Height);
                writer.WriteNumber("sizeBytes", file.SizeBytes);
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
            WriteDiagnostics(writer, result.Diagnostics);
        }).ConfigureAwait(false);
    }

    internal static async Task WriteAssembleAsync(TextWriter output, PdfAssemblyResult result, bool json) {
        if (!json) {
            if (!result.Succeeded) return;
            await output.WriteLineAsync(result.OutputPath).ConfigureAwait(false);
            await output.WriteLineAsync(Count(result.PageCount) + " page(s) from " + Count(result.SourceCount) + " normalized source(s)").ConfigureAwait(false);
            return;
        }
        await WriteJsonAsync(output, writer => {
            WriteStatus(writer, AssembleSchema, result.Status, result.FailureKind, result.Summary);
            writer.WriteString("outputPath", result.OutputPath);
            writer.WriteNumber("sourceCount", result.SourceCount);
            writer.WriteNumber("pageCount", result.PageCount);
            writer.WriteNumber("inputBytes", result.InputBytes);
            writer.WriteNumber("outputBytes", result.OutputBytes);
            WriteDiagnostics(writer, result.Diagnostics);
        }).ConfigureAwait(false);
    }

    internal static async Task WritePrintPlanAsync(TextWriter output, PrintPlan plan, string inputPath, bool json) {
        if (!json) {
            await output.WriteLineAsync("Source pages: " + Count(plan.SourcePageCount)).ConfigureAwait(false);
            await output.WriteLineAsync("Selected pages: " + string.Join(',', plan.SelectedPages)).ConfigureAwait(false);
            await output.WriteLineAsync("Sheets: " + Count(plan.Sheets.Count)).ConfigureAwait(false);
            await output.WriteLineAsync("Color: " + plan.ColorMode).ConfigureAwait(false);
            foreach (PrintSheet sheet in plan.Sheets) {
                await output.WriteLineAsync(
                    "Sheet " + Count(sheet.SheetNumber) + ": " +
                    sheet.PaperSize.Width.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) + " x " +
                    sheet.PaperSize.Height.ToPoints().ToString("0.##", CultureInfo.InvariantCulture) + " pt; pages " +
                    string.Join(',', sheet.Placements.Select(static placement => placement.PageNumber))).ConfigureAwait(false);
            }
            return;
        }
        await WriteJsonAsync(output, writer => {
            writer.WriteString("schema", PrintPlanSchema);
            writer.WriteString("inputPath", inputPath);
            writer.WriteNumber("sourcePageCount", plan.SourcePageCount);
            writer.WriteStartArray("selectedPages");
            foreach (int page in plan.SelectedPages) writer.WriteNumberValue(page);
            writer.WriteEndArray();
            writer.WriteNumber("sheetCount", plan.Sheets.Count);
            writer.WriteString("colorMode", plan.ColorMode.ToString().ToLowerInvariant());
            writer.WriteStartArray("sheets");
            foreach (PrintSheet sheet in plan.Sheets) {
                writer.WriteStartObject();
                writer.WriteNumber("sheetNumber", sheet.SheetNumber);
                writer.WriteNumber("paperWidth", Points(sheet.PaperSize.Width.ToPoints()));
                writer.WriteNumber("paperHeight", Points(sheet.PaperSize.Height.ToPoints()));
                writer.WriteStartArray("placements");
                foreach (PrintPlacement placement in sheet.Placements) {
                    writer.WriteStartObject();
                    writer.WriteNumber("pageNumber", placement.PageNumber);
                    writer.WriteNumber("x", Points(placement.X));
                    writer.WriteNumber("y", Points(placement.Y));
                    writer.WriteNumber("width", Points(placement.Width));
                    writer.WriteNumber("height", Points(placement.Height));
                    writer.WriteNumber("scale", Math.Round(placement.Scale, 4));
                    writer.WriteBoolean("clipped", placement.IsClipped);
                    writer.WriteEndObject();
                }
                writer.WriteEndArray();
                writer.WriteEndObject();
            }
            writer.WriteEndArray();
        }).ConfigureAwait(false);
    }

    private static void WriteStatus(Utf8JsonWriter writer, string schema, OfficeWorkflowStatus status, OfficeWorkflowFailureKind failureKind, string summary) {
        writer.WriteString("schema", schema);
        writer.WriteString("status", status.ToString());
        writer.WriteString("failureKind", failureKind.ToString());
        writer.WriteBoolean("succeeded", status == OfficeWorkflowStatus.Completed);
        writer.WriteString("summary", summary);
    }

    private static void WriteDiagnostics(Utf8JsonWriter writer, IReadOnlyList<OfficeDiagnostic> diagnostics) {
        writer.WriteStartArray("diagnostics");
        foreach (OfficeDiagnostic diagnostic in diagnostics) {
            writer.WriteStartObject();
            writer.WriteString("severity", diagnostic.Severity.ToString());
            writer.WriteString("code", diagnostic.Code);
            writer.WriteString("message", diagnostic.Message);
            var details = new SortedDictionary<string, string>(StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> detail in diagnostic.Details) if (detail.Key != "stage") details[detail.Key] = detail.Value;
            if (diagnostic.Format is { } source) {
                details["source"] = source;
                details["lossKind"] = diagnostic.LossKind.ToString();
            }
            if (diagnostic.Location is { } location) details["location"] = location;
            if (details.Count != 0) {
                writer.WriteStartObject("details");
                foreach (KeyValuePair<string, string> detail in details) writer.WriteString(detail.Key, detail.Value);
                writer.WriteEndObject();
            }
            writer.WriteEndObject();
        }
        writer.WriteEndArray();
    }

    private static async Task WriteJsonAsync(TextWriter output, Action<Utf8JsonWriter> write) {
        using var bytes = new MemoryStream();
        using (var writer = new Utf8JsonWriter(bytes, new JsonWriterOptions { Indented = true })) {
            writer.WriteStartObject();
            write(writer);
            writer.WriteEndObject();
        }
        await output.WriteLineAsync(Encoding.UTF8.GetString(bytes.ToArray())).ConfigureAwait(false);
    }

    private static double Points(double value) => Math.Round(value, 2);

    private static string Count(long value) => value.ToString(CultureInfo.InvariantCulture);
}
