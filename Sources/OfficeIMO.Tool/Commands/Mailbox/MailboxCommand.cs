using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Tool.Commands.Mailbox;

internal static class MailboxCommand {
    internal const string Usage = """
OfficeIMO.Tool - Verified Outlook mailbox migration

Usage:
  officeimo mailbox plan <source.pst> <destination> [--allow-loss] [--max-items <count>]
    [--resume] [--checkpoint-interval <count>]
  officeimo mailbox migrate <source.pst> <destination> [--allow-loss] [--max-items <count>]
    [--resume] [--checkpoint-interval <count>]
  officeimo mailbox verify <destination>

  --allow-loss                    Report known loss as warnings and publish the result instead of failing.
  --max-items <count>             Bound the number of source items inspected. The default is 1,000,000.
  --resume                        Use the saved checkpoint for the same source, destination and options.
  --checkpoint-interval <count>  Record progress after this many inspected items. The default is 128.

The destination is a new migration bundle containing Thunderbird Local Folders.
The commands write versioned JSON to standard output.
""";

    internal static async Task<int> RunAsync(string[] args, Stream output, TextWriter error, CancellationToken token) {
        if (args.Length == 0 || args[0] == "help" || args.Any(argument => argument is "--help" or "-h")) {
            using var writer = new StreamWriter(output, leaveOpen: true);
            await writer.WriteLineAsync(Usage).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.Success;
        }

        MailboxArguments arguments;
        try {
            arguments = MailboxArguments.Parse(args);
        } catch (ArgumentException exception) {
            return await FailAsync(error, OfficeImoToolExitCode.Usage, exception.Message).ConfigureAwait(false);
        }

        try {
            token.ThrowIfCancellationRequested();
            switch (arguments.Operation) {
                case MailboxOperation.Plan:
                    EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration(
                        arguments.Source!, arguments.Destination, arguments.Options, token);
                    await WriteJsonAsync(output, "officeimo.mailbox.plan.v1", plan,
                        MailboxCommandJsonContext.V1.MailboxPlanResult).ConfigureAwait(false);
                    return (int)(plan.CanMigrate ? OfficeImoToolExitCode.Success : OfficeImoToolExitCode.ValidationFailed);
                case MailboxOperation.Migrate:
                    EmailStoreThunderbirdMigrationReport migration = EmailStore.MigrateToThunderbird(
                        arguments.Source!, arguments.Destination, arguments.Options, cancellationToken: token);
                    await WriteJsonAsync(output, "officeimo.mailbox.migrate.v1", migration,
                        MailboxCommandJsonContext.V1.MailboxMigrationResult).ConfigureAwait(false);
                    return (int)MigrationExitCode(migration);
                case MailboxOperation.Verify:
                    EmailStoreThunderbirdMigrationVerification verification = EmailStore.VerifyThunderbirdMigration(
                        arguments.Destination, token);
                    await WriteJsonAsync(output, "officeimo.mailbox.verify.v1", verification,
                        MailboxCommandJsonContext.V1.MailboxVerificationResult).ConfigureAwait(false);
                    return (int)(verification.IsSuccessful ? OfficeImoToolExitCode.Success : OfficeImoToolExitCode.ValidationFailed);
                default:
                    throw new InvalidOperationException("The mailbox operation is unsupported.");
            }
        } catch (OperationCanceledException) {
            return await FailAsync(error, OfficeImoToolExitCode.Cancelled, "Mailbox operation cancelled.").ConfigureAwait(false);
        } catch (Exception exception) when (exception is FileNotFoundException or DirectoryNotFoundException) {
            return await FailAsync(error, OfficeImoToolExitCode.InputNotFound, exception.Message).ConfigureAwait(false);
        } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException or OfficeLimitExceededException
            || OfficeIMO.Core.Internal.OfficeInputFailure.Is(exception)) {
            return await FailAsync(error, OfficeImoToolExitCode.UnsupportedInput, exception.Message).ConfigureAwait(false);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or InvalidOperationException or ArgumentException) {
            return await FailAsync(error, OfficeImoToolExitCode.OperationFailed, exception.Message).ConfigureAwait(false);
        }
    }

    private static OfficeImoToolExitCode MigrationExitCode(EmailStoreThunderbirdMigrationReport report) {
        if (report.IsCommitted) return OfficeImoToolExitCode.Success;
        return report.Diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_DESTINATION_EXISTS")
            ? OfficeImoToolExitCode.OutputFailed
            : OfficeImoToolExitCode.OperationFailed;
    }

    private static async Task WriteJsonAsync<T>(Stream output, string schema, T result, JsonTypeInfo<MailboxCommandResult<T>> typeInfo) {
        // A completed migration must still report publication if cancellation arrived after it committed.
        await JsonSerializer.SerializeAsync(output, new MailboxCommandResult<T>(schema, result), typeInfo).ConfigureAwait(false);
        await output.WriteAsync("\n"u8.ToArray().AsMemory()).ConfigureAwait(false);
    }

    private static async Task<int> FailAsync(TextWriter error, OfficeImoToolExitCode code, string message) {
        await error.WriteLineAsync(message).ConfigureAwait(false);
        return (int)code;
    }
}

internal sealed record MailboxCommandResult<T>(string Schema, T Result);

[JsonSourceGenerationOptions(UseStringEnumConverter = true)]
[JsonSerializable(typeof(MailboxCommandResult<EmailStoreThunderbirdMigrationPlan>), TypeInfoPropertyName = "MailboxPlanResult")]
[JsonSerializable(typeof(MailboxCommandResult<EmailStoreThunderbirdMigrationReport>), TypeInfoPropertyName = "MailboxMigrationResult")]
[JsonSerializable(typeof(MailboxCommandResult<EmailStoreThunderbirdMigrationVerification>), TypeInfoPropertyName = "MailboxVerificationResult")]
internal sealed partial class MailboxCommandJsonContext : JsonSerializerContext {
    internal static MailboxCommandJsonContext V1 { get; } = new(new JsonSerializerOptions { WriteIndented = true, PropertyNamingPolicy = new V1Names() });

    // Scripts read these names, so they stay when a property of the report is renamed.
    private sealed class V1Names : JsonNamingPolicy {
        public override string ConvertName(string name) => name switch {
            "ItemsScanned" => "inspectedItems",
            "ItemsWritten" => "writtenItems",
            "ItemsSkipped" => "skippedItems",
            _ => CamelCase.ConvertName(name)
        };
    }
}
