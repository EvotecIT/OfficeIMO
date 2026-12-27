using System.Globalization;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Tool.Commands.Mailbox;

internal enum MailboxOperation { Plan, Migrate, Verify }

internal sealed record MailboxArguments(MailboxOperation Operation, string? Source, string Destination, EmailStoreThunderbirdMigrationOptions? Options) {
    internal static MailboxArguments Parse(string[] args) {
        if (args[0] == "verify") {
            if (args.Length != 2 || IsOption(args[1])) {
                throw new ArgumentException("Specify one migration bundle for mailbox verify.");
            }
            return new MailboxArguments(MailboxOperation.Verify, null, Path.GetFullPath(args[1]), null);
        }

        MailboxOperation operation = args[0] switch {
            "plan" => MailboxOperation.Plan,
            "migrate" => MailboxOperation.Migrate,
            _ => throw new ArgumentException("Choose mailbox plan, migrate or verify.")
        };
        if (args.Length < 3 || IsOption(args[1]) || IsOption(args[2])) {
            throw new ArgumentException("Specify a source PST and a destination directory.");
        }

        var options = new EmailStoreThunderbirdMigrationOptions();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int index = 3; index < args.Length; index++) {
            string option = args[index];
            if (!seen.Add(option)) throw new ArgumentException("Duplicate mailbox option: " + option);
            switch (option) {
                case "--allow-loss":
                    options.LossPolicy = OfficeLossPolicy.Report;
                    break;
                case "--max-items":
                    options.MaxItems = ReadPositiveCount(ReadValue(args, ref index), option);
                    break;
                case "--checkpoint-interval":
                    options.CheckpointInterval = ReadPositiveCount(ReadValue(args, ref index), option);
                    break;
                case "--resume":
                    options.Resume = true;
                    break;
                default:
                    throw new ArgumentException("Unknown mailbox option: " + option);
            }
        }

        return new MailboxArguments(operation, Path.GetFullPath(args[1]), Path.GetFullPath(args[2]), options);
    }

    private static string ReadValue(string[] args, ref int index) {
        string option = args[index];
        if (++index >= args.Length || IsOption(args[index])) throw new ArgumentException("Specify a value for " + option + ".");
        return args[index];
    }

    private static int ReadPositiveCount(string value, string option) {
        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int count) || count < 1) {
            throw new ArgumentException("Specify a positive integer for " + option + ".");
        }
        return count;
    }

    private static bool IsOption(string value) => value.StartsWith("--", StringComparison.Ordinal);
}
