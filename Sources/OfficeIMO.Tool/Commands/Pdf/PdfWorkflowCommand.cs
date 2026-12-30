using System.Globalization;
using OfficeIMO.Ocr;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Commands.Workflow;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands.Pdf;

internal static class PdfWorkflowCommand {
    internal const string Usage = """
OfficeIMO.Tool - PDF workflows

Usage:
  officeimo pdf extract-assets <input.pdf> [<input.pdf> ...] --output-directory <new-folder> [--preserve-image-format] [--password-env <name>]
             [--max-pages <count>] [--max-input-bytes <bytes>] [--max-output-bytes <bytes>]
  officeimo pdf extract <input.pdf> --pages <selection> --output <copy.pdf> [--force]
  officeimo pdf split <input.pdf> --output-directory <new-folder> [--pages-per-document <count>] [--force]
  officeimo pdf decrypt <input.pdf> --password-env <owner-password-variable> --output <copy.pdf> [--force]
  officeimo pdf flatten <input.pdf> --output <copy.pdf> --acknowledge-raster-output
             [--pages <selection>] [--dpi 36..600] [--force]
  officeimo pdf ocr <input.pdf> --output <copy.pdf> --ocr-provider <id>
             --ocr-provider-assembly <provider.dll> [--ocr-language <language>]
             [--ocr-option <key=value>] [--ocr-min-confidence 0..1] [--pages <selection>] [--dpi 36..600] [--force]
  officeimo pdf optimize <input.pdf> --output <copy.pdf> [--image-quality original|high|medium|low]
             [--target-size <bytes|100KB|1MB>] [--force]
  officeimo pdf optimize <input.pdf> --estimate [--image-quality original|high|medium|low] [--target-size <bytes|100KB|1MB>]
  officeimo pdf sanitize <input.pdf> --output <copy.pdf> [--force]
  officeimo pdf convert-to-pdfa <input.pdf> --output <copy.pdf> [--profile 1b|2b|2u|3b|3u|4|4f]
             [--attachments remove|refuse] [--font <family>[:bold|italic|bold-italic]=<font.ttf>]...
             [--font-substitution installed-fonts|none]
             [--output-intent <profile.icc> --output-condition-identifier <id>] [--password-env <name>] [--force]
  officeimo pdf page-numbers <input.pdf> --output <copy.pdf> [--text <pattern>] [--start <number>]
             [--position top-left|top-center|top-right|bottom-left|bottom-center|bottom-right] [--font-size 6..36]
             [--pages <selection>] [--force]
  officeimo pdf watermark <input.pdf> --output <copy.pdf> --text <words> [--size 10..100] [--opacity 1..100]
             [--direction diagonal|level] [--color gray|red|blue] [--behind-content] [--pages <selection>] [--force]
  officeimo pdf crop <input.pdf> --output <copy.pdf> [--margin <points>] [--margin-left <points>] [--margin-top <points>]
             [--margin-right <points>] [--margin-bottom <points>] [--pages <selection>] [--force]
  officeimo pdf protect <input.pdf> --output <copy.pdf> [--open-password-env <name>]
             [--permissions-password-env <name>] [--deny printing,copying,changes] [--password-env <name>] [--force]
  officeimo pdf sign <input.pdf> --output <copy.pdf> --certificate <file.pfx> [--certificate-password-env <name>]
             [--reason <text>] [--location <text>] [--page <number>|last]
             [--position top-left|top-center|top-right|bottom-left|bottom-center|bottom-right|<left>,<top>]
             [--image <picture>] [--timestamp-server <url>] [--password-env <name>] [--force]
  officeimo pdf repair <input.pdf> --output <copy.pdf> [--force]
  officeimo pdf repair <input.pdf> --plan
  officeimo pdf providers [--ocr-provider-assembly <provider.dll>]
  officeimo pdf redact <command> [options]
  officeimo pdf redline <old.pdf> <new.pdf> --output <annotated.pdf> [--changes <changes.json>] [--report <report.html>] [--algorithm myers|patience|histogram] [--ignore-case] [--password-env <name>] [--comparison-password-env <name>] [--force]

Page selections preserve order and repeats and accept 1-3,last, odd, even, all, and ! exclusions.
Passwords are read only from the environment variables that the -env options name, never from command-line values or result JSON.
All writes require a separate explicit output. Use a new folder for asset extraction.
Other workflows refuse existing outputs unless --force is supplied.
Flattening renders page appearances only: native text, forms, links, signatures, and attachments are omitted.
Page numbers and watermarks stay on one line: long text gets smaller, down to 6 points, or is refused.
Numbering counts from the first page of the document, also when --pages leaves some out.
Crop margins are distances from the page edges as displayed. Cropped content is hidden, not removed; use redact to remove it.
Page numbers, watermark, crop, protect and repair refuse a signed PDF, because the change would break its signature.
Restrictions (--deny) need --permissions-password-env. Without --open-password-env, anybody can open the copy.
Signing keeps earlier signatures valid. The certificate is a .pfx or .p12 file.
The signature is invisible unless --page, --position or --image is given. Then a box of 200 by 64 points shows the signer,
reason, location, date and image, by default at the bottom right of page 1. <left>,<top> are points from the page edges.
--timestamp-server adds a trusted RFC 3161 timestamp. Only that server is contacted, and it receives a hash, not the PDF.
If the timestamp can't be obtained or its authority isn't trusted on this computer, nothing is written.
repair --plan reports whether a repair is needed and possible, without writing a file.
OCR adds searchable text to the source pages; recognition confidence is provider evidence, not a correctness guarantee.
Optimization is lossless unless --image-quality or --target-size allows photos and scans to lose detail. A target size keeps
the best quality that fits; when none fits, the smallest copy is written and standard error says so. --estimate writes nothing.
PDF/A conversion writes a PDF/A copy, or refuses (exit 4) and writes nothing. Standard error lists every change or
violation; the JSON pdfA report keeps exact counts and is trimmed to the output budget (truncated=true).
--attachments defaults to remove; pass --attachments refuse to keep a source with embedded files unconverted.
Each supplied --font family needs a regular face.
An encrypted source needs its owner password. Supplied fonts are tried before installed fonts unless
--font-substitution none; a face is embedded only when its glyph widths match the page and its licence allows it.
Optional OCR provider assemblies and executable settings must be trusted by the invoking host.
Resource options: --max-pages 1..100000 (default 100, or 500 for extract-assets; split bounds parts),
  --max-input-bytes 1..2147483591 (default 268435456), --max-output-bytes 1..2147483591 (default 536870912),
  --max-pixels-per-page 1..100000000 (flatten/ocr; default25000000).
JSON results contain bounded artifact metadata and diagnostic codes, never document or OCR text.
""";

    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error,
        CancellationToken cancellationToken = default, OcrEngineCatalog? ocrCatalog = null) {
        try {
            PdfWorkflowArguments parsed = PdfWorkflowArguments.Parse(args);
            if (parsed.Help) { await output.WriteLineAsync(Usage).ConfigureAwait(false); return 0; }
            var catalog = ocrCatalog ?? new OcrEngineCatalog();
            PdfOcrProviderLoader.LoadExplicitAssemblies(catalog, parsed.ProviderAssemblies);
            var service = new OfficeImoAgentService(new AgentPathPolicy(), pdfOcrCatalog: catalog, pdfOcrProviderOptions: parsed.ProviderOptions,
                pdfPasswordEnvironmentVariables: parsed.PasswordVariables,
                pdfTimestampServers: parsed.Signing.TimestampServer is { } timestampServer ? [timestampServer] : null);
            if (parsed.Operation == "providers") {
                await output.WriteLineAsync(AgentJson.Serialize(service.PdfOcrProviders().ToArray())).ConfigureAwait(false); return 0;
            }
            AgentPdfAReport? completeReport = null;
            AgentPdfWorkflowResult result = parsed.Operation switch {
                "extract-assets" => service.ExtractPdfAssets(parsed.AssetInputs, parsed.Output!, parsed.CompositeSoftMasks,
                    parsed.Settings, cancellationToken: cancellationToken),
                "split" => await service.SplitPdfAsync(parsed.Input!, parsed.Output!, parsed.PagesPerDocument, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "convert-to-pdfa" => await service.ConvertToPdfAAsync(parsed.Input!, parsed.Output!, parsed.PdfA, parsed.Settings,
                    maxOutputCharacters: 64000, completeReport: report => completeReport = report, cancellationToken: cancellationToken).ConfigureAwait(false),
                "ocr" => await service.SearchablePdfAsync(parsed.Input!, parsed.Output!, parsed.Provider!, parsed.Settings, parsed.Language, parsed.Confidence, cancellationToken: cancellationToken).ConfigureAwait(false),
                "page-numbers" => await service.AddPdfPageNumbersAsync(parsed.Input!, parsed.Output!, parsed.PageNumbers, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "watermark" => await service.AddPdfWatermarkAsync(parsed.Input!, parsed.Output!, parsed.Watermark, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "crop" => await service.CropPdfAsync(parsed.Input!, parsed.Output!, parsed.Crop, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "protect" => await service.ProtectPdfAsync(parsed.Input!, parsed.Output!, parsed.Protection, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "sign" => await service.SignPdfAsync(parsed.Input!, parsed.Output!, parsed.Signing, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "repair" when parsed.PlanOnly => await service.PlanPdfRepairAsync(parsed.Input!, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "repair" => await service.RepairPdfAsync(parsed.Input!, parsed.Output!, parsed.Settings, cancellationToken: cancellationToken).ConfigureAwait(false),
                "optimize" when parsed.Estimate => service.EstimatePdfOptimization(parsed.Input!, parsed.Optimization!, parsed.Settings, cancellationToken: cancellationToken),
                _ => await service.PdfAsync(parsed.Input!, parsed.Output!, parsed.Operation, parsed.Settings, optimization: parsed.Optimization, cancellationToken: cancellationToken).ConfigureAwait(false)
            };
            await output.WriteLineAsync(AgentJson.Serialize(result)).ConfigureAwait(false);
            // Standard error lists the complete report; the JSON report is bounded with exact counts.
            if (completeReport is { } report) await WritePdfAReportAsync(report, error).ConfigureAwait(false);
            if (result.Optimization?.TargetSizeReached == false)
                await error.WriteLineAsync((result.Optimization.Estimated
                    ? "The target size is unlikely to be reached; the smallest readable copy is estimated at "
                    : "The target size cannot be reached; the smallest readable copy has ") + result.Optimization.OptimizedBytes.ToString(CultureInfo.InvariantCulture) + " bytes.").ConfigureAwait(false);
            if (result.Succeeded) return 0;
            if (result.Summary is { } reason) await error.WriteLineAsync(reason).ConfigureAwait(false);
            await error.WriteLineAsync("PDF " + parsed.Operation + " " + result.Status.ToLowerInvariant() + "; " + string.Join(", ", result.Diagnostics.Select(item => item.Code))).ConfigureAwait(false);
            return WorkflowCommand.MapStatus(Enum.Parse<OfficeWorkflowStatus>(result.Status), Enum.Parse<OfficeWorkflowFailureKind>(result.FailureKind));
        } catch (AgentUsageException exception) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false); return (int)OfficeImoToolExitCode.Usage;
        } catch (OperationCanceledException) {
            await error.WriteLineAsync("PDF workflow cancelled.").ConfigureAwait(false); return (int)OfficeImoToolExitCode.Cancelled;
        } catch (FileNotFoundException) {
            await error.WriteLineAsync("The input file or configured optional provider assembly was not found.").ConfigureAwait(false); return (int)OfficeImoToolExitCode.InputNotFound;
        } catch (Exception exception) {
            // Optional providers own arbitrary messages; do not echo provider errors or secret configuration.
            await error.WriteLineAsync("PDF workflow failed: " + (OfficeIMO.Workflows.WorkflowFailureText.Describe(exception) ?? exception.GetType().Name)).ConfigureAwait(false); return (int)OfficeImoToolExitCode.OperationFailed;
        }
    }

    private static async Task WritePdfAReportAsync(AgentPdfAReport report, TextWriter error) {
        foreach (AgentPdfAEntry violation in report.Violations) await error.WriteLineAsync("violation " + Describe(violation)).ConfigureAwait(false);
        foreach (AgentPdfAEntry change in report.Changes) await error.WriteLineAsync("change " + Describe(change)).ConfigureAwait(false);
        int omitted = report.ChangeCount + report.ViolationCount - report.Changes.Count - report.Violations.Count;
        await error.WriteLineAsync(report.Profile + ": " + report.ChangeCount + " change(s), " + report.ViolationCount + " violation(s)" +
            (omitted > 0 ? "; " + omitted + " not listed" : string.Empty) + ".").ConfigureAwait(false);
    }

    private static string Describe(AgentPdfAEntry entry) => entry.Code +
        (entry.Location is null ? string.Empty : " at " + entry.Location) +
        (entry.ObjectNumber is int number && entry.Location != "object " + number ? " (object " + number + ")" : string.Empty) + ": " + entry.Message;
}
