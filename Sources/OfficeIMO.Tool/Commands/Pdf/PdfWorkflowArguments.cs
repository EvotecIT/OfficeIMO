using System.Globalization;
using OfficeIMO.Tool.Agent;

namespace OfficeIMO.Tool.Commands.Pdf;

internal sealed class PdfWorkflowArguments {
    internal string Operation { get; private set; } = "";
    internal string? Input { get; private set; }
    internal List<string> AssetInputs { get; } = [];
    internal bool CompositeSoftMasks { get; private set; } = true;
    internal string? Output { get; private set; }
    internal string? Provider { get; private set; }
    internal string? Language { get; private set; }
    internal double Confidence { get; private set; } = 0.5;
    internal int PagesPerDocument { get; private set; } = 1;
    internal bool Help { get; private set; }
    internal IList<string> ProviderAssemblies { get; } = new List<string>();
    internal Dictionary<string, string> ProviderOptions { get; } = new(StringComparer.Ordinal);
    internal PdfWorkflowSettings Settings { get; private set; } = new();
    internal PdfAWorkflowSettings PdfA { get; private set; } = new();
    internal OfficeIMO.Pdf.PdfOptimizationOptions? Optimization { get; private set; }
    internal bool Estimate { get; private set; }

    internal PdfPageNumberSettings PageNumbers { get; private set; } = new();
    internal PdfWatermarkSettings Watermark { get; private set; } = new();
    internal PdfCropSettings Crop { get; private set; } = new();
    internal PdfProtectionSettings Protection { get; private set; } = new();
    internal PdfSigningSettings Signing { get; private set; } = new();
    internal bool PlanOnly { get; private set; }

    /// <summary>Every password variable the command names. The person running it admits them by naming them.</summary>
    internal IReadOnlyList<string> PasswordVariables => new[] {
        Settings.PasswordEnvironmentVariable, Protection.OpenPasswordEnvironmentVariable,
        Protection.PermissionsPasswordEnvironmentVariable, Signing.CertificatePasswordEnvironmentVariable
    }.OfType<string>().ToArray();

    internal static PdfWorkflowArguments Parse(string[] args) {
        var result = new PdfWorkflowArguments();
        if (args.Length == 0 || IsHelp(args[0])) { result.Help = true; return result; }
        result.Operation = args[0].ToLowerInvariant();
        if (result.Operation is not ("extract" or "split" or "decrypt" or "flatten" or "ocr" or "optimize" or "sanitize" or "convert-to-pdfa" or "extract-assets" or "providers" or
            "page-numbers" or "watermark" or "crop" or "protect" or "sign" or "repair"))
            throw new AgentUsageException("Unknown PDF workflow '" + args[0] + "'.");
        string? pages = null, password = null, profile = null, attachments = null, fontSubstitution = null, outputIntent = null, outputCondition = null, imageQuality = null;
        long? targetSize = null;
        var fonts = new List<string>();
        string? text = null, position = null, direction = null, color = null, openPassword = null, permissionsPassword = null,
            certificate = null, certificatePassword = null, reason = null, location = null, page = null, image = null, timestampServer = null;
        string[] deny = [];
        int start = 1;
        double fontSize = 10, size = 65, opacity = 25, margin = 0;
        double? marginLeft = null, marginTop = null, marginRight = null, marginBottom = null;
        bool behind = false;
        bool force = false, acknowledge = false;
        int maxPages = result.Operation == "extract-assets" ? new OfficeIMO.Pdf.PdfAssetExtractionOptions().MaxPages : 100;
        double dpi = 150;
        long maxPixels = 25_000_000, inputBytes = 256L * 1024 * 1024, outputBytes = 512L * 1024 * 1024;
        for (int index = 1; index < args.Length; index++) {
            string option = args[index];
            if (IsHelp(option)) { result.Help = true; return result; }
            switch (option) {
                case "--output": if (result.Operation is "extract-assets" or "split") throw new AgentUsageException(result.Operation + " writes a folder: use --output-directory <new-folder>."); result.Output = Value(args, ref index, option); break;
                case "--output-directory": Only(result.Operation, option, "extract-assets", "split"); result.Output = Value(args, ref index, option); break;
                case "--pages": Only(result.Operation, option, "extract", "flatten", "ocr", "page-numbers", "watermark", "crop"); pages = Value(args, ref index, option); break;
                case "--pages-per-document": Only(result.Operation, option, "split"); result.PagesPerDocument = Integer(Value(args, ref index, option), option); break;
                case "--text": Only(result.Operation, option, "page-numbers", "watermark"); text = TextValue(args, ref index, option); break;
                case "--start": Only(result.Operation, option, "page-numbers"); start = Integer(Value(args, ref index, option), option); break;
                case "--position": Only(result.Operation, option, "page-numbers", "sign"); position = Value(args, ref index, option); break;
                case "--font-size": Only(result.Operation, option, "page-numbers"); fontSize = Number(Value(args, ref index, option), option); break;
                case "--size": Only(result.Operation, option, "watermark"); size = Number(Value(args, ref index, option), option); break;
                case "--opacity": Only(result.Operation, option, "watermark"); opacity = Number(Value(args, ref index, option), option); break;
                case "--direction": Only(result.Operation, option, "watermark"); direction = Value(args, ref index, option); break;
                case "--color": Only(result.Operation, option, "watermark"); color = Value(args, ref index, option); break;
                case "--behind-content": Only(result.Operation, option, "watermark"); behind = true; break;
                case "--margin": Only(result.Operation, option, "crop"); margin = Number(Value(args, ref index, option), option); break;
                case "--margin-left": Only(result.Operation, option, "crop"); marginLeft = Number(Value(args, ref index, option), option); break;
                case "--margin-top": Only(result.Operation, option, "crop"); marginTop = Number(Value(args, ref index, option), option); break;
                case "--margin-right": Only(result.Operation, option, "crop"); marginRight = Number(Value(args, ref index, option), option); break;
                case "--margin-bottom": Only(result.Operation, option, "crop"); marginBottom = Number(Value(args, ref index, option), option); break;
                case "--open-password-env": Only(result.Operation, option, "protect"); openPassword = Value(args, ref index, option); break;
                case "--permissions-password-env": Only(result.Operation, option, "protect"); permissionsPassword = Value(args, ref index, option); break;
                case "--certificate": Only(result.Operation, option, "sign"); certificate = Value(args, ref index, option); break;
                case "--certificate-password-env": Only(result.Operation, option, "sign"); certificatePassword = Value(args, ref index, option); break;
                case "--reason": Only(result.Operation, option, "sign"); reason = TextValue(args, ref index, option); break;
                case "--location": Only(result.Operation, option, "sign"); location = TextValue(args, ref index, option); break;
                case "--page": Only(result.Operation, option, "sign"); page = Value(args, ref index, option); break;
                case "--image": Only(result.Operation, option, "sign"); image = Value(args, ref index, option); break;
                case "--timestamp-server": Only(result.Operation, option, "sign"); timestampServer = Value(args, ref index, option); break;
                case "--deny": Only(result.Operation, option, "protect"); deny = Value(args, ref index, option).Split(','); break;
                case "--plan": Only(result.Operation, option, "repair"); result.PlanOnly = true; break;
                case "--max-pages":
                    if (result.Operation is "page-numbers" or "watermark" or "crop" or "protect" or "sign" or "repair")
                        throw new AgentUsageException(option + " is not supported by " + result.Operation + ".");
                    maxPages = Integer(Value(args, ref index, option), option); break;
                case "--dpi": Only(result.Operation, option, "flatten", "ocr"); dpi = Number(Value(args, ref index, option), option); break;
                case "--max-pixels-per-page": Only(result.Operation, option, "flatten", "ocr"); maxPixels = Long(Value(args, ref index, option), option); break;
                case "--max-input-bytes": inputBytes = Long(Value(args, ref index, option), option); break;
                case "--max-output-bytes": outputBytes = Long(Value(args, ref index, option), option); break;
                case "--password-env": password = Value(args, ref index, option); break;
                case "--force": force = true; break;
                case "--preserve-image-format": Only(result.Operation, option, "extract-assets"); result.CompositeSoftMasks = false; break;
                case "--profile": Only(result.Operation, option, "convert-to-pdfa"); profile = Value(args, ref index, option); break;
                case "--attachments": Only(result.Operation, option, "convert-to-pdfa"); attachments = Value(args, ref index, option); break;
                case "--font": Only(result.Operation, option, "convert-to-pdfa"); fonts.Add(Value(args, ref index, option)); break;
                case "--font-substitution": Only(result.Operation, option, "convert-to-pdfa"); fontSubstitution = Value(args, ref index, option); break;
                case "--output-intent": Only(result.Operation, option, "convert-to-pdfa"); outputIntent = Value(args, ref index, option); break;
                case "--output-condition-identifier": Only(result.Operation, option, "convert-to-pdfa"); outputCondition = Value(args, ref index, option); break;
                case "--acknowledge-raster-output": Only(result.Operation, option, "flatten"); acknowledge = true; break;
                case "--image-quality": Only(result.Operation, option, "optimize"); imageQuality = Value(args, ref index, option); break;
                case "--target-size": Only(result.Operation, option, "optimize"); targetSize = PdfOptimizationSettings.ParseSize(Value(args, ref index, option), option); break;
                case "--estimate": Only(result.Operation, option, "optimize"); result.Estimate = true; break;
                case "--ocr-provider": Only(result.Operation, option, "ocr"); result.Provider = Value(args, ref index, option); break;
                case "--ocr-language": Only(result.Operation, option, "ocr"); result.Language = Value(args, ref index, option); break;
                case "--ocr-min-confidence": Only(result.Operation, option, "ocr"); result.Confidence = Number(Value(args, ref index, option), option); break;
                case "--ocr-provider-assembly": Only(result.Operation, option, "ocr", "providers"); result.ProviderAssemblies.Add(Value(args, ref index, option)); break;
                case "--ocr-option": Only(result.Operation, option, "ocr"); AddProviderOption(result.ProviderOptions, Value(args, ref index, option)); break;
                default:
                    if (option.StartsWith('-')) throw new AgentUsageException("Unknown PDF option '" + option + "'.");
                    if (result.Operation == "extract-assets") {
                        if (result.AssetInputs.Count == 100) throw new AgentUsageException("extract-assets accepts at most 100 inputs.");
                        result.AssetInputs.Add(option);
                        result.Input ??= option;
                    } else {
                        if (result.Input is not null) throw new AgentUsageException("PDF workflows accept one input file.");
                        result.Input = option;
                    }
                    break;
            }
        }
        result.Settings = new PdfWorkflowSettings {
            Pages = pages, PasswordEnvironmentVariable = password, Overwrite = force, AcknowledgeRasterOutput = acknowledge,
            MaxPages = maxPages, Dpi = dpi, MaximumPixelsPerPage = maxPixels,
            MaxInputBytes = inputBytes, MaxOutputBytes = outputBytes
        };
        result.Settings.Validate();
        result.PdfA = new PdfAWorkflowSettings {
            Profile = profile ?? "2b", Attachments = attachments ?? "remove", FontSubstitution = fontSubstitution ?? "installed-fonts",
            Fonts = fonts, OutputIntent = outputIntent, OutputConditionIdentifier = outputCondition
        };
        result.PdfA.Validate();
        if (result.Operation == "optimize") result.Optimization = PdfOptimizationSettings.Create(imageQuality, targetSize);
        if (result.Operation == "providers") {
            if (args.Skip(1).Where((_, index) => index % 2 == 0).Any(token => token != "--ocr-provider-assembly"))
                throw new AgentUsageException("providers accepts only --ocr-provider-assembly options.");
            return result;
        }
        result.PageNumbers = new PdfPageNumberSettings { Text = text ?? "{n}", Start = start, Position = position ?? "bottom-center", FontSize = fontSize };
        result.Watermark = new PdfWatermarkSettings {
            Text = text ?? string.Empty, Size = size, Opacity = opacity, Direction = direction ?? "diagonal", Color = color ?? "gray", BehindContent = behind
        };
        result.Crop = new PdfCropSettings { Margin = margin, Left = marginLeft, Top = marginTop, Right = marginRight, Bottom = marginBottom };
        result.Protection = new PdfProtectionSettings {
            OpenPasswordEnvironmentVariable = openPassword, PermissionsPasswordEnvironmentVariable = permissionsPassword, Deny = deny
        };
        result.Signing = new PdfSigningSettings {
            Certificate = certificate ?? string.Empty, CertificatePasswordEnvironmentVariable = certificatePassword, Reason = reason, Location = location,
            Page = page, Position = position, Image = image, TimestampServer = timestampServer
        };
        if (result.Operation == "sign" && certificate is null) throw new AgentUsageException("sign requires --certificate <file.pfx>.");
        if (result.Operation == "watermark" && text is null) throw new AgentUsageException("watermark requires --text <words>.");
        if (result.PlanOnly) {
            if (result.Input is null || result.Output is not null) throw new AgentUsageException("repair --plan requires one input and writes nothing.");
            return result;
        }
        if (result.Estimate) {
            if (result.Input is null || result.Output is not null) throw new AgentUsageException("--estimate requires one input and writes no output.");
            return result;
        }
        if (result.Input is null || result.Output is null) throw new AgentUsageException(result.Operation is "extract-assets" or "split"
            ? result.Operation + " requires one input and --output-directory <new-folder>."
            : "PDF workflows require one input and --output <new-path>.");
        if (result.Operation == "extract-assets" && force) throw new AgentUsageException("extract-assets requires a new folder.");
        if (result.Operation == "ocr" && result.Provider is null) throw new AgentUsageException("ocr requires --ocr-provider <registered-id>.");
        return result;
    }

    internal static void AddProviderOption(Dictionary<string, string> options, string value) {
        int split = value.IndexOf('=');
        if (split <= 0 || !options.TryAdd(value[..split], value[(split + 1)..]))
            throw new AgentUsageException("OCR options require unique key=value entries.");
        if (options.Count > 128 || options.Sum(pair => (long)pair.Key.Length + pair.Value.Length) > 64 * 1024)
            throw new AgentUsageException("OCR options exceed their scalar configuration budget.");
    }

    internal static string Value(string[] args, ref int index, string option) => ++index < args.Length &&
        !string.IsNullOrWhiteSpace(args[index]) && !args[index].StartsWith('-') ? args[index] : throw new AgentUsageException(option + " requires a value.");
    /// <summary>Words can start with a dash, as in "- {n} -"; option names start with two.</summary>
    private static string TextValue(string[] args, ref int index, string option) => ++index < args.Length &&
        !string.IsNullOrWhiteSpace(args[index]) && !args[index].StartsWith("--", StringComparison.Ordinal) ? args[index] : throw new AgentUsageException(option + " requires a value.");
    private static int Integer(string value, string option) => int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int number) ? number : throw new AgentUsageException(option + " requires an integer.");
    private static long Long(string value, string option) => long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long number) ? number : throw new AgentUsageException(option + " requires an integer.");
    private static double Number(string value, string option) => double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) && double.IsFinite(number) ? number : throw new AgentUsageException(option + " requires a finite number.");
    private static bool IsHelp(string value) => value is "help" or "--help" or "-h";
    private static void Only(string operation, string option, params string[] allowed) {
        if (!allowed.Contains(operation)) throw new AgentUsageException(option + " is not supported by " + operation + ".");
    }
}
