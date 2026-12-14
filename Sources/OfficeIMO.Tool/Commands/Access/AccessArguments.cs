using System.Globalization;

namespace OfficeIMO.Tool.Commands.Access;

internal enum AccessOperation {
    Inspect,
    Edit,
    Convert,
    ExportTable,
    ExportAttachments,
    Compare
}

internal sealed record AccessArguments(
    AccessOperation Operation,
    string Input,
    string? ComparisonInput,
    string? Table,
    string? Column,
    string? Destination,
    long? MaximumInputBytes,
    long? MaximumRows,
    long? MaximumAttachmentBytes,
    bool DryRun = false,
    bool AllowLoss = false,
    string? Changes = null) {
    internal static AccessArguments Parse(string[] args) {
        AccessOperation operation = args[0] switch {
            "edit" => AccessOperation.Edit,
            "convert" => AccessOperation.Convert,
            "inspect" => AccessOperation.Inspect,
            "export-table" => AccessOperation.ExportTable,
            "export-attachments" => AccessOperation.ExportAttachments,
            "compare" => AccessOperation.Compare,
            _ => throw new ArgumentException("Choose an Access operation: inspect, edit, convert, export-table, export-attachments or compare.")
        };
        bool edits = operation == AccessOperation.Edit;
        bool converts = operation == AccessOperation.Convert;
        bool exports = operation is AccessOperation.ExportTable or AccessOperation.ExportAttachments;
        var inputs = new List<string>(2);
        var options = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int index = 1; index < args.Length; index++) {
            string argument = args[index];
            if (!argument.StartsWith("-", StringComparison.Ordinal)) {
                if (string.IsNullOrWhiteSpace(argument)) throw new ArgumentException("Access input paths cannot be empty.");
                inputs.Add(argument);
                continue;
            }

            if (((converts || edits) && argument == "--dry-run") || (converts && argument == "--allow-loss")) {
                if (!options.TryAdd(argument, "")) throw new ArgumentException("Duplicate Access option: " + argument + ".");
                continue;
            }
            bool accepted = argument == "--max-input-bytes" ||
                ((operation == AccessOperation.ExportTable || converts || edits) && argument == "--output") ||
                (operation == AccessOperation.ExportAttachments && argument == "--output-directory") ||
                (edits && argument == "--changes") ||
                (operation != AccessOperation.Inspect && argument == "--max-rows") ||
                ((exports || operation == AccessOperation.Compare) && argument == "--table") ||
                (operation == AccessOperation.ExportAttachments && argument is "--column" or "--max-attachment-bytes");
            if (!accepted) throw new ArgumentException("Unknown option for this Access operation: " + argument + ".");
            if (++index >= args.Length || string.IsNullOrWhiteSpace(args[index]) ||
                args[index].StartsWith("--", StringComparison.Ordinal)) {
                throw new ArgumentException("Specify a value for " + argument + ".");
            }
            if (!options.TryAdd(argument, args[index])) throw new ArgumentException("Duplicate Access option: " + argument + ".");
        }

        bool compare = operation == AccessOperation.Compare;
        if (inputs.Count != (compare ? 2 : 1)) {
            throw new ArgumentException(compare ? "Access comparison requires two input files." : "This Access operation requires one input file.");
        }
        options.TryGetValue("--table", out string? table);
        options.TryGetValue("--column", out string? column);
        if (!options.TryGetValue("--output", out string? destination)) options.TryGetValue("--output-directory", out destination);
        options.TryGetValue("--changes", out string? changes);
        if (edits && (changes == null || destination == null || Path.GetExtension(destination).ToLowerInvariant() is not (".mdb" or ".accdb")))
            throw new ArgumentException("Access editing requires --changes and a new --output of the same format.");
        if (converts && (destination == null || Path.GetExtension(destination).ToLowerInvariant() is not (".mdb" or ".accdb")))
            throw new ArgumentException("Access conversion requires --output ending in .mdb or .accdb.");
        if (exports && (table == null || destination == null))
            throw new ArgumentException(operation == AccessOperation.ExportAttachments
                ? "Attachment export requires --table and --output-directory."
                : "Access table export requires --table and --output.");
        if (operation == AccessOperation.ExportAttachments && column == null)
            throw new ArgumentException("Attachment export requires --column.");
        if (compare && table == null && options.ContainsKey("--max-rows"))
            throw new ArgumentException("Use --table to request a row comparison before setting --max-rows.");
        if (operation == AccessOperation.ExportTable && !IsTableDestination(destination!))
            throw new ArgumentException("Access table export requires an output path ending in .csv or .xlsx.");

        return new AccessArguments(operation, inputs[0], compare ? inputs[1] : null, table, column, destination,
            ReadPositive(options, "--max-input-bytes", int.MaxValue),
            ReadPositive(options, "--max-rows"),
            ReadPositive(options, "--max-attachment-bytes"), options.ContainsKey("--dry-run"), options.ContainsKey("--allow-loss"), changes);
    }

    private static bool IsTableDestination(string path) => Path.GetExtension(path).ToLowerInvariant() is ".csv" or ".xlsx";

    private static long? ReadPositive(IReadOnlyDictionary<string, string> options, string name, long maximum = long.MaxValue) {
        if (!options.TryGetValue(name, out string? text)) return null;
        if (!long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out long value) || value < 1 || value > maximum)
            throw new ArgumentException(name + " requires a positive integer no greater than " + maximum.ToString(CultureInfo.InvariantCulture) + ".");
        return value;
    }
}
