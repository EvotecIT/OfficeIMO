using System.Text;
using System.Text.Json;
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class MailboxCommandTests {
    [Fact]
    public async Task MailboxDispatchReportsPlanPublicationAndVerificationAsVersionedJson() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Tool.Mailbox.Tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string source = Path.Combine(directory, "Source archive.pst");
            string destination = Path.Combine(directory, "Migrated archive");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(source)) {
                EmailStoreFolderId inbox = writer.AddFolder("Example");
                var message = EmailDocument.Create().Subject("Mailbox transport proof");
                message.Body.Text = "One message for the mailbox command.";
                writer.AddItem(inbox, message);
                writer.Complete();
            }

            var plan = await RunAsync(["plan", source, destination, "--allow-loss"]);
            Assert.Equal((int)OfficeImoToolExitCode.Success, plan.ExitCode);
            Assert.Empty(plan.Error);
            using JsonDocument planJson = JsonDocument.Parse(plan.Output);
            JsonElement planned = ReadResult(planJson, "officeimo.mailbox.plan.v1");
            Assert.True(planned.GetProperty("canMigrate").GetBoolean());
            Assert.False(Directory.Exists(destination));
            string checkpoint = Assert.IsType<string>(planned.GetProperty("checkpointDirectory").GetString());
            Assert.False(Directory.Exists(checkpoint));

            string[] migrate = ["migrate", source, destination, "--allow-loss", "--checkpoint-interval", "1"];
            var migration = await RunAsync(migrate);
            Assert.Equal((int)OfficeImoToolExitCode.Success, migration.ExitCode);
            Assert.Empty(migration.Error);
            using JsonDocument migrationJson = JsonDocument.Parse(migration.Output);
            JsonElement published = ReadResult(migrationJson, "officeimo.mailbox.migrate.v1");
            Assert.True(published.GetProperty("isCommitted").GetBoolean());
            Assert.Equal(1, published.GetProperty("inspectedItems").GetInt32());
            Assert.Equal(1, published.GetProperty("writtenItems").GetInt32());
            Assert.Equal(0, published.GetProperty("skippedItems").GetInt32());

            var refused = await RunAsync(migrate);
            Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, refused.ExitCode);
            using JsonDocument refusedJson = JsonDocument.Parse(refused.Output);
            Assert.False(ReadResult(refusedJson, "officeimo.mailbox.migrate.v1").GetProperty("isCommitted").GetBoolean());
            Assert.Equal(JsonValueKind.String, ReadResult(refusedJson, "officeimo.mailbox.migrate.v1").GetProperty("diagnostics")[0].GetProperty("severity").ValueKind);

            var resumed = await RunAsync([.. migrate, "--resume"]);
            Assert.Equal((int)OfficeImoToolExitCode.Success, resumed.ExitCode);
            Assert.Empty(resumed.Error);
            using JsonDocument resumedJson = JsonDocument.Parse(resumed.Output);
            JsonElement resumedResult = ReadResult(resumedJson, "officeimo.mailbox.migrate.v1");
            Assert.True(resumedResult.GetProperty("isCommitted").GetBoolean());
            Assert.True(resumedResult.GetProperty("wasResumed").GetBoolean());

            var verification = await RunAsync(["verify", destination]);
            Assert.Equal((int)OfficeImoToolExitCode.Success, verification.ExitCode);
            Assert.Empty(verification.Error);
            using JsonDocument verificationJson = JsonDocument.Parse(verification.Output);
            JsonElement reopened = ReadResult(verificationJson, "officeimo.mailbox.verify.v1");
            Assert.True(reopened.GetProperty("isSuccessful").GetBoolean());
            Assert.Equal(1, reopened.GetProperty("itemCount").GetInt32());
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task ReceivedMailMigratesWithoutAllowingLoss() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Tool.Mailbox.Tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string source = Path.Combine(directory, "mail.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(source)) {
                writer.AddItem(writer.AddFolder("Example"), EmailDocument.Load(Encoding.ASCII.GetBytes(
                    "DKIM-Signature: v=1; a=rsa-sha256; d=example.test; s=a; h=from; bh=AAAA; b=BBBB\r\nFrom: a@example.test\r\n" +
                    "To: b@example.test\r\nSubject: Received\r\nDate: Mon, 02 Mar 2026 10:00:00 +0000\r\n\r\nBody\r\n")));
                writer.Complete();
            }

            var migration = await RunAsync(["migrate", source, Path.Combine(directory, "Migrated")]);

            Assert.Equal((int)OfficeImoToolExitCode.Success, migration.ExitCode);
            Assert.Contains("EMAIL_TRANSPORT_SIGNATURE_INVALIDATED", migration.Output, StringComparison.Ordinal);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public async Task MailboxDispatchReturnsTheCancellationExitCode() {
        var result = await RunAsync(["verify", "unopened-mailbox"], new CancellationToken(canceled: true));

        Assert.Equal((int)OfficeImoToolExitCode.Cancelled, result.ExitCode);
        Assert.Empty(result.Output);
    }

    private static JsonElement ReadResult(JsonDocument document, string schema) {
        Assert.Equal(schema, document.RootElement.GetProperty("schema").GetString());
        return document.RootElement.GetProperty("result");
    }

    private static async Task<(int ExitCode, string Output, string Error)> RunAsync(string[] args, CancellationToken token = default) {
        await using var input = new MemoryStream();
        await using var output = new MemoryStream();
        using var error = new StringWriter();
        int exitCode = await OfficeImoToolApp.RunAsync(["mailbox", .. args], input, output, error, token);
        return (exitCode, Encoding.UTF8.GetString(output.ToArray()), error.ToString());
    }
}
