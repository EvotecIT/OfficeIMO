using System.Globalization;
using System.Net;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands.Workflow;

internal static class WorkflowPrintCommand {
    internal static async Task<int> RunAsync(string[] args, TextWriter output, TextWriter error, CancellationToken token,
        IPrintService? printerService = null) {
        if (args.Skip(1).Any(argument => argument is "--help" or "-h")) {
            await output.WriteLineAsync(WorkflowCommand.Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }
        args = TakeConnectionOptions(args, out PrintServiceOptions connection);
        IPrintService service = printerService ?? new PrintService(connection);
        if (args[0] == "printers") {
            string? queueName = null, mode = null;
            bool listJson = true;
            for (int index = 1; index < args.Length; index++) {
                string option = args[index];
                if (option is not ("--paper-sources" or "--capabilities" or "--status" or "--format") || ++index >= args.Length || args[index].StartsWith("--", StringComparison.Ordinal))
                    throw new WorkflowUsageException("Use printers [--capabilities <printer> | --paper-sources <printer> | --status <printer>] [--format json|text].");
                if (option == "--format") {
                    listJson = WorkflowOutput.ParseJson(args[index]);
                    continue;
                }
                if (queueName != null) throw new WorkflowUsageException("Choose one of --capabilities, --paper-sources or --status.");
                queueName = args[index];
                mode = option;
            }
            if (queueName == null) {
                await WorkflowOutput.WritePrintersAsync(output, await service.GetPrintersAsync(token).ConfigureAwait(false), listJson).ConfigureAwait(false);
            } else if (mode == "--status") {
                await WorkflowOutput.WritePrinterStatusAsync(output, await service.GetPrinterStatusAsync(queueName, token).ConfigureAwait(false), listJson).ConfigureAwait(false);
            } else {
                PrinterCapabilities found = await service.GetCapabilitiesAsync(queueName, token).ConfigureAwait(false);
                if (mode == "--capabilities") await WorkflowOutput.WritePrinterCapabilitiesAsync(output, found, listJson).ConfigureAwait(false);
                else await WorkflowOutput.WritePaperSourcesAsync(output, queueName, found.PaperSources, listJson).ConfigureAwait(false);
            }
            return (int)OfficeImoToolExitCode.Success;
        }
        if (args[0] == "print-job") return await RunJobAsync(args, output, service, token).ConfigureAwait(false);

        var planner = new List<string> { "print-plan" };
        string? printer = null, paperSource = null, outputFile = null, mediaType = null;
        int copies = 1;
        bool json = true, rasterGrayscale = false, borderless = false, preferDirect = false, preflight = false, exact = false;
        double dpi = 300;
        PrintDuplex duplex = PrintDuplex.PrinterDefault;
        PrintQuality quality = PrintQuality.PrinterDefault;
        var finishings = new List<PrintFinishing>();
        for (int index = 1; index < args.Length; index++) {
            string option = args[index];
            if (option == "--preflight") { preflight = true; continue; }
            if (option == "--require-exact") { exact = true; continue; }
            if (option == "--prefer-direct") { preferDirect = true; continue; }
            if (option == "--raster-grayscale") {
                rasterGrayscale = true;
                continue;
            }
            if (option == "--borderless") {
                borderless = true;
                continue;
            }
            if (option is "--format" or "--printer" or "--copies" or "--duplex" or "--paper-source" or "--dpi" or "--output-file" or "--finishing" or "--quality" or "--media-type") {
                if (++index >= args.Length) throw new WorkflowUsageException(option + " requires a value.");
                string value = args[index];
                switch (option) {
                    case "--format": json = WorkflowOutput.ParseJson(value); break;
                    case "--printer": printer = value; break;
                    case "--paper-source": paperSource = value; break;
                    case "--media-type": mediaType = value; break;
                    case "--finishing":
                        foreach (string item in value.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)) {
                            string name = item.Replace("-", string.Empty);
                            if (!Enum.TryParse(name, ignoreCase: true, out PrintFinishing finishing) || !Enum.IsDefined(finishing) || int.TryParse(name, out _))
                                throw new WorkflowUsageException("Unknown finishing '" + item + "'. Use names such as staple, staple-top-left, punch or fold-half.");
                            finishings.Add(finishing);
                        }
                        break;
                    case "--quality": quality = value switch {
                        "default" => PrintQuality.PrinterDefault, "draft" => PrintQuality.Draft, "normal" => PrintQuality.Normal, "high" => PrintQuality.High,
                        _ => throw new WorkflowUsageException("Quality must be default, draft, normal, or high.")
                    }; break;
                    case "--output-file": outputFile = Path.GetFullPath(value); break;
                    case "--copies":
                        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out copies) || copies is < 1 or > 100)
                            throw new WorkflowUsageException("Copies must be between 1 and 100.");
                        break;
                    case "--dpi":
                        if (!double.TryParse(value, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out dpi) || !double.IsFinite(dpi) || dpi is < 72 or > 600)
                            throw new WorkflowUsageException("Printing resolution must be between 72 and 600 DPI.");
                        break;
                    case "--duplex": duplex = value switch {
                        "default" => PrintDuplex.PrinterDefault, "off" => PrintDuplex.SingleSided,
                        "long" => PrintDuplex.LongEdge, "short" => PrintDuplex.ShortEdge,
                        _ => throw new WorkflowUsageException("Duplex must be default, off, long, or short.")
                    }; break;
                }
            } else planner.Add(option);
        }
        if (printer is not null && string.IsNullOrWhiteSpace(printer)) throw new WorkflowUsageException("--printer requires a queue name or IPP URI.");
        WorkflowArguments parsed = WorkflowArguments.Parse(planner.ToArray());
        if (parsed.Command != WorkflowCommandKind.PrintPlan) throw new WorkflowUsageException("Choose a document and supported print-plan options.");
        string input = Path.GetFullPath(parsed.Inputs[0]);
        string? password = parsed.ReadPassword();
        if (password is not null && !string.Equals(Path.GetExtension(input), ".pdf", StringComparison.OrdinalIgnoreCase))
            throw new WorkflowUsageException("--password-env applies only to PDF input.");
        try {
            PrintRequest request = PrintRequest.FromFile(input, printer).WithConversion();
            request.Layout = parsed.CreatePrintLayout();
            request.PdfPassword = password;
            PrintDeliveryOptions delivery = request.Delivery;
            delivery.Copies = copies;
            delivery.Duplex = duplex;
            delivery.PaperSourceId = paperSource;
            delivery.OutputFilePath = outputFile;
            delivery.MaximumRasterDpi = dpi;
            delivery.RasterizeGrayscale = rasterGrayscale;
            delivery.Finishings = finishings;
            delivery.Quality = quality;
            delivery.MediaTypeId = mediaType;
            delivery.Borderless = borderless;
            delivery.RequireExactSettings = exact;
            delivery.PreferDirectDelivery = preferDirect;
            if (preflight) {
                PrintPreflight check = await service.PreflightAsync(request, token).ConfigureAwait(false);
                await WorkflowOutput.WritePreflightAsync(output, check, json).ConfigureAwait(false);
                return (int)(check.CanSubmit ? OfficeImoToolExitCode.Success : OfficeImoToolExitCode.OutputFailed);
            }
            PrintResult result = await service.PrintAsync(request, token).ConfigureAwait(false);
            if (result.Conversion is { } conversion)
                foreach (OfficeDiagnostic diagnostic in conversion.Diagnostics.Where(item => item.Severity != OfficeDiagnosticSeverity.Information))
                    await error.WriteLineAsync("Conversion " + diagnostic.Severity.ToString().ToLowerInvariant() + ": " + diagnostic.Message).ConfigureAwait(false);
            foreach (string diagnostic in result.Diagnostics) await error.WriteLineAsync(diagnostic).ConfigureAwait(false);
            PrintSubmission receipt = result.Submission;
            await WorkflowOutput.WritePrintAsync(output, receipt, input, json).ConfigureAwait(false);
            foreach (PrintSetting setting in receipt.IgnoredSettings)
                await error.WriteLineAsync("The printer does not support " + (setting.Attribute ?? WorkflowOutput.Kebab(setting.Kind)) + " " + setting.Requested + "; the job was printed without it.").ConfigureAwait(false);
            if (receipt.CleanupWarning != null) await error.WriteLineAsync(receipt.CleanupWarning).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        } catch (PrinterException exception) {
            await error.WriteLineAsync(exception.Message).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        }
    }

    /// <summary>
    /// Removes the printer connection options, which every printer command accepts: --printer-user with --printer-password-env for printers that
    /// ask for a password, --trust-certificate for a self-signed ipps:// certificate, and the two choices about unencrypted connections.
    /// </summary>
    internal static string[] TakeConnectionOptions(string[] args, out PrintServiceOptions options) {
        options = new PrintServiceOptions();
        var rest = new List<string>();
        string? user = null, passwordVariable = null;
        for (int index = 0; index < args.Length; index++) {
            string option = args[index];
            if (option is "--require-encryption" or "--allow-unencrypted-credentials") {
                options.RequireEncryption |= option == "--require-encryption";
                options.AllowUnencryptedCredentials |= option == "--allow-unencrypted-credentials";
                continue;
            }
            if (option is not ("--printer-user" or "--printer-password-env" or "--trust-certificate")) {
                rest.Add(option);
                continue;
            }
            if (++index >= args.Length) throw new WorkflowUsageException(option + " requires a value.");
            string value = args[index];
            switch (option) {
                case "--printer-user": user = value; break;
                case "--printer-password-env": passwordVariable = value; break;
                default: options.TrustedCertificateFingerprints.Add(value); break;
            }
        }
        if (user is null != passwordVariable is null) throw new WorkflowUsageException("--printer-user and --printer-password-env are used together.");
        if (user is not null) {
            string password = Environment.GetEnvironmentVariable(passwordVariable!)
                ?? throw new WorkflowUsageException("The environment variable '" + passwordVariable + "' named by --printer-password-env is not set.");
            options.Credentials = new NetworkCredential(user, password);
        }
        return rest.ToArray();
    }

    /// <summary>print-job status|wait|cancel --printer &lt;printer&gt; --job &lt;id&gt; [--timeout &lt;seconds&gt;] [--format json|text]</summary>
    private static async Task<int> RunJobAsync(string[] args, TextWriter output, IPrintService service, CancellationToken token) {
        string action = args.Length > 1 ? args[1] : string.Empty;
        if (action is not ("status" or "wait" or "cancel")) throw new WorkflowUsageException("Use print-job status|wait|cancel --printer <printer> --job <id>.");
        string? printer = null, job = null;
        double timeout = 300;
        bool json = true;
        for (int index = 2; index < args.Length; index++) {
            string option = args[index];
            if (++index >= args.Length) throw new WorkflowUsageException(option + " requires a value.");
            string value = args[index];
            switch (option) {
                case "--printer": printer = value; break;
                case "--job": job = value; break;
                case "--format": json = WorkflowOutput.ParseJson(value); break;
                case "--timeout" when action == "wait":
                    if (!double.TryParse(value, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out timeout) || !double.IsFinite(timeout) || timeout is <= 0 or > 86400)
                        throw new WorkflowUsageException("The timeout must be from 1 through 86400 seconds.");
                    break;
                default: throw new WorkflowUsageException("Unknown option '" + option + "'.");
            }
        }
        if (string.IsNullOrWhiteSpace(printer) || string.IsNullOrWhiteSpace(job)) throw new WorkflowUsageException("print-job requires --printer and --job.");
        PrintJobStatus status = action switch {
            "cancel" => await service.CancelJobAsync(printer!, job!, token).ConfigureAwait(false),
            "wait" => await service.WaitForJobAsync(printer!, job!, TimeSpan.FromSeconds(timeout), cancellationToken: token).ConfigureAwait(false),
            _ => await service.GetJobAsync(printer!, job!, token).ConfigureAwait(false)
        };
        await WorkflowOutput.WritePrintJobAsync(output, status, json).ConfigureAwait(false);
        return (int)OfficeImoToolExitCode.Success;
    }
}
