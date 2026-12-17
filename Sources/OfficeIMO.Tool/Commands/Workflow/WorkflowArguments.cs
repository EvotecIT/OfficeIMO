using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Commands.Workflow;

internal enum WorkflowCommandKind {
    Help,
    ExportPages,
    Assemble,
    PrintPlan
}

internal sealed class WorkflowArguments {
    internal WorkflowCommandKind Command { get; private set; }
    internal IReadOnlyList<string> Inputs { get; private set; } = [];
    internal string? OutputPath { get; private set; }
    internal string? Pages { get; private set; }
    internal OfficeImageExportFormat ImageFormat { get; private set; } = OfficeImageExportFormat.Png;
    internal bool Json { get; private set; } = true;
    internal double TargetDpi { get; private set; } = 144D;
    internal int? MaxDimension { get; private set; }
    internal bool Force { get; private set; }
    internal bool IncludeSubdirectories { get; private set; } = true;
    internal OfficePageSize? PaperSize { get; private set; }
    internal PrintOrientation Orientation { get; private set; } = PrintOrientation.Automatic;
    internal int PagesPerSheet { get; private set; } = 1;
    internal PrintScaleMode ScaleMode { get; private set; } = PrintScaleMode.Fit;
    internal double? Margin { get; private set; }
    internal double? MarginLeft { get; private set; }
    internal double? MarginTop { get; private set; }
    internal double? MarginRight { get; private set; }
    internal double? MarginBottom { get; private set; }
    internal double CustomScalePercent { get; private set; } = 100D;
    internal PrintAlignment Alignment { get; private set; } = PrintAlignment.Center;
    internal PrintPageSubset PageSubset { get; private set; }
    internal PrintColorMode ColorMode { get; private set; }
    internal string? PasswordEnvironmentVariable { get; private set; }

    internal PrintLayoutOptions CreatePrintLayout() {
        var layout = new PrintLayoutOptions {
            PageSelector = ParsePages(Pages), PaperSize = PaperSize, Orientation = Orientation, PagesPerSheet = PagesPerSheet, ScaleMode = ScaleMode,
            MarginLeft = Length(MarginLeft), MarginTop = Length(MarginTop), MarginRight = Length(MarginRight), MarginBottom = Length(MarginBottom),
            CustomScalePercent = CustomScalePercent, Alignment = Alignment, PageSubset = PageSubset, ColorMode = ColorMode
        };
        if (Length(Margin) is { } margin) layout.Margin = margin;
        return layout;
    }

    private static OfficeLength? Length(double? points) => points is { } value ? OfficeLength.Points(value) : null;

    private static OfficePageSelector? ParsePages(string? pages) {
        if (pages is null) return null;
        return OfficePageSelector.TryParse(pages, out OfficePageSelector? selector) ? selector : throw new WorkflowUsageException("The page selection '" + pages + "' is not valid. Use pages and ranges such as 1-3,last.");
    }

    /// <summary>Reads the source password through the shared environment-variable binding; passwords never appear on the command line.</summary>
    internal string? ReadPassword() {
        try {
            return new OfficeIMO.Tool.Agent.PdfWorkflowSettings { PasswordEnvironmentVariable = PasswordEnvironmentVariable }.Password();
        } catch (OfficeIMO.Tool.Agent.AgentUsageException error) {
            throw new WorkflowUsageException("--password-env: " + error.Message);
        }
    }

    internal static WorkflowArguments Parse(string[] args) {
        if (args.Length == 0 || IsHelp(args[0])) return new WorkflowArguments { Command = WorkflowCommandKind.Help };

        var parsed = new WorkflowArguments {
            Command = args[0].ToLowerInvariant() switch {
                "export-pages" => WorkflowCommandKind.ExportPages,
                "assemble" => WorkflowCommandKind.Assemble,
                "print-plan" => WorkflowCommandKind.PrintPlan,
                _ => throw new WorkflowUsageException("Unknown workflow command '" + args[0] + "'.")
            }
        };
        var inputs = new List<string>();
        for (int index = 1; index < args.Length; index++) {
            string token = args[index];
            if (IsHelp(token)) return new WorkflowArguments { Command = WorkflowCommandKind.Help };
            switch (token) {
                case "--output-directory":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.ExportPages);
                    parsed.OutputPath = ReadValue(args, ref index, token);
                    break;
                case "--output":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.Assemble);
                    parsed.OutputPath = ReadValue(args, ref index, token);
                    break;
                case "--pages":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.ExportPages, WorkflowCommandKind.PrintPlan);
                    parsed.Pages = ReadValue(args, ref index, token);
                    break;
                case "--format":
                    parsed.Json = WorkflowOutput.ParseJson(ReadValue(args, ref index, token),
                        parsed.Command == WorkflowCommandKind.ExportPages ? "--image-format" : null);
                    break;
                case "--image-format":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.ExportPages);
                    parsed.ImageFormat = ParseImageFormat(ReadValue(args, ref index, token));
                    break;
                case "--dpi":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.ExportPages);
                    parsed.TargetDpi = ParseDouble(ReadValue(args, ref index, token), token, 36D, 600D);
                    break;
                case "--max-dimension":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.ExportPages);
                    parsed.MaxDimension = ParseInt(ReadValue(args, ref index, token), token, 1, 20_000);
                    break;
                case "--force":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.ExportPages, WorkflowCommandKind.Assemble);
                    parsed.Force = true;
                    break;
                case "--no-recursive":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.Assemble);
                    parsed.IncludeSubdirectories = false;
                    break;
                case "--password-env":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.PasswordEnvironmentVariable = ReadValue(args, ref index, token);
                    break;
                case "--paper":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.PaperSize = ParsePaper(ReadValue(args, ref index, token));
                    break;
                case "--orientation":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.Orientation = ParseOrientation(ReadValue(args, ref index, token));
                    break;
                case "--pages-per-sheet":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.PagesPerSheet = ParsePagesPerSheet(ReadValue(args, ref index, token));
                    break;
                case "--scale":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.ScaleMode = ParseScale(ReadValue(args, ref index, token));
                    break;
                case "--margin":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.Margin = ParseDouble(ReadValue(args, ref index, token), token, 0D, 200D);
                    break;
                case "--margin-left": case "--margin-top": case "--margin-right": case "--margin-bottom":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    double margin = ParseDouble(ReadValue(args, ref index, token), token, 0D, 1000D);
                    if (token == "--margin-left") parsed.MarginLeft = margin;
                    if (token == "--margin-top") parsed.MarginTop = margin;
                    if (token == "--margin-right") parsed.MarginRight = margin;
                    if (token == "--margin-bottom") parsed.MarginBottom = margin;
                    break;
                case "--custom-scale":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.CustomScalePercent = ParseDouble(ReadValue(args, ref index, token), token, 1D, 1000D);
                    break;
                case "--alignment":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.Alignment = ReadValue(args, ref index, token).ToLowerInvariant() switch {
                        "center" => PrintAlignment.Center, "top-left" => PrintAlignment.TopLeft,
                        "top" => PrintAlignment.Top, "top-right" => PrintAlignment.TopRight,
                        "left" => PrintAlignment.Left, "right" => PrintAlignment.Right,
                        "bottom-left" => PrintAlignment.BottomLeft, "bottom" => PrintAlignment.Bottom,
                        "bottom-right" => PrintAlignment.BottomRight,
                        _ => throw new WorkflowUsageException("Alignment must be center, top-left, top, top-right, left, right, bottom-left, bottom, or bottom-right.")
                    };
                    break;
                case "--page-subset":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.PageSubset = ReadValue(args, ref index, token).ToLowerInvariant() switch {
                        "all" => PrintPageSubset.All, "odd" => PrintPageSubset.Odd, "even" => PrintPageSubset.Even,
                        _ => throw new WorkflowUsageException("Page subset must be all, odd, or even.")
                    };
                    break;
                case "--color":
                    EnsureCommand(parsed.Command, token, WorkflowCommandKind.PrintPlan);
                    parsed.ColorMode = ReadValue(args, ref index, token).ToLowerInvariant() switch {
                        "color" => PrintColorMode.Color, "grayscale" => PrintColorMode.Grayscale,
                        _ => throw new WorkflowUsageException("Color must be color or grayscale.")
                    };
                    break;
                default:
                    if (token.StartsWith("-", StringComparison.Ordinal)) {
                        throw new WorkflowUsageException("Unknown option '" + token + "'.");
                    }
                    inputs.Add(token);
                    break;
            }
        }
        parsed.Inputs = inputs;
        parsed.Validate();
        return parsed;
    }

    private void Validate() {
        switch (Command) {
            case WorkflowCommandKind.ExportPages:
                RequireInputs(exactCount: 1);
                RequireOutput("export-pages", "--output-directory <folder>");
                break;
            case WorkflowCommandKind.Assemble:
                if (Inputs.Count == 0) throw new WorkflowUsageException("assemble requires at least one source path.");
                RequireOutput("assemble", "--output <path>");
                break;
            case WorkflowCommandKind.PrintPlan:
                RequireInputs(exactCount: 1);
                break;
        }
    }

    private void RequireInputs(int exactCount) {
        if (Inputs.Count != exactCount) {
            throw new WorkflowUsageException(CommandName(Command) + " requires exactly one input PDF.");
        }
    }

    private void RequireOutput(string command, string option) {
        if (string.IsNullOrWhiteSpace(OutputPath)) throw new WorkflowUsageException(command + " requires " + option + ".");
    }

    private static string CommandName(WorkflowCommandKind command) => command switch {
        WorkflowCommandKind.ExportPages => "export-pages",
        WorkflowCommandKind.PrintPlan => "print-plan",
        _ => command.ToString().ToLowerInvariant()
    };

    private static string ReadValue(string[] args, ref int index, string option) {
        if (++index >= args.Length || string.IsNullOrWhiteSpace(args[index]) || args[index].StartsWith("-", StringComparison.Ordinal)) {
            throw new WorkflowUsageException(option + " requires a value.");
        }
        return args[index];
    }

    private static void EnsureCommand(WorkflowCommandKind command, string option, params WorkflowCommandKind[] allowed) {
        if (!allowed.Contains(command)) {
            throw new WorkflowUsageException(option + " is not valid with " + CommandName(command) + ".");
        }
    }

    private static int ParseInt(string value, string option, int minimum, int maximum) {
        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed) || parsed < minimum || parsed > maximum) {
            throw new WorkflowUsageException(option + " must be between " + minimum + " and " + maximum + ".");
        }
        return parsed;
    }

    private static double ParseDouble(string value, string option, double minimum, double maximum) {
        if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) ||
            !double.IsFinite(parsed) || parsed < minimum || parsed > maximum) {
            throw new WorkflowUsageException(option + " must be between " + minimum.ToString(CultureInfo.InvariantCulture) +
                                             " and " + maximum.ToString(CultureInfo.InvariantCulture) + ".");
        }
        return parsed;
    }

    private static OfficeImageExportFormat ParseImageFormat(string value) => value.ToLowerInvariant() switch {
        "png" => OfficeImageExportFormat.Png,
        "jpg" or "jpeg" => OfficeImageExportFormat.Jpeg,
        "webp" => OfficeImageExportFormat.Webp,
        "tif" or "tiff" => OfficeImageExportFormat.Tiff,
        "svg" => OfficeImageExportFormat.Svg,
        _ => throw new WorkflowUsageException("Unknown image format '" + value + "'.")
    };

    private static OfficePageSize ParsePaper(string value) => value.ToLowerInvariant() switch {
        "a4" => OfficePageSizes.A4,
        "letter" => OfficePageSizes.Letter,
        "legal" => OfficePageSizes.Legal,
        "a3" => OfficePageSizes.A3,
        _ => throw new WorkflowUsageException("Paper must be A4, Letter, Legal, or A3.")
    };

    private static PrintOrientation ParseOrientation(string value) => value.ToLowerInvariant() switch {
        "auto" or "automatic" => PrintOrientation.Automatic,
        "portrait" => PrintOrientation.Portrait,
        "landscape" => PrintOrientation.Landscape,
        _ => throw new WorkflowUsageException("Orientation must be auto, portrait, or landscape.")
    };

    private static int ParsePagesPerSheet(string value) {
        int parsed = ParseInt(value, "--pages-per-sheet", 1, 9);
        return parsed is 1 or 2 or 4 or 6 or 9
            ? parsed
            : throw new WorkflowUsageException("--pages-per-sheet must be 1, 2, 4, 6, or 9.");
    }

    private static PrintScaleMode ParseScale(string value) => value.ToLowerInvariant() switch {
        "fit" => PrintScaleMode.Fit,
        "actual" or "actual-size" => PrintScaleMode.ActualSize,
        "fill" => PrintScaleMode.Fill,
        "custom" => PrintScaleMode.Custom,
        _ => throw new WorkflowUsageException("Scale must be fit, actual, fill, or custom.")
    };

    private static bool IsHelp(string value) => value is "help" or "--help" or "-h";
}

internal sealed class WorkflowUsageException : Exception {
    internal WorkflowUsageException(string message) : base(message) { }
}
