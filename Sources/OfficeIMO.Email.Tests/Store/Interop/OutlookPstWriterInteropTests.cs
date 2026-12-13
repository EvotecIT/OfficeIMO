using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
#if NET5_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Email.Store.Tests;

public sealed partial class OutlookPstWriterInteropTests {
    [ScanPstInteropFact(allowOutlookOptIn: true)]
    public void Generated_unicode_pst_passes_scanpst_without_repair_or_byte_changes() {
        ScanWithoutRepair("basic", path => WriteInteropStore(path, empty: false));
    }

    [ScanPstInteropFact]
    public void Generated_pst_with_direct_and_embedded_ole_objects_passes_scanpst() {
        ScanWithoutRepair("ole-attachments", path => {
            byte[] payload = OfficeCompoundFileWriter.Write(new[] {
                new OfficeCompoundStream("CONTENTS",
                    Encoding.ASCII.GetBytes("OfficeIMO synthetic OLE content"))
            });
            var embedded = new EmailDocument { Subject = "Embedded OLE message", MessageClass = "IPM.Note" };
            embedded.Attachments.Add(CreateOleAttachment(payload));
            var outer = new EmailDocument { Subject = "Direct OLE message", MessageClass = "IPM.Note" };
            outer.Body.Text = "OfficeIMO synthetic OLE parent";
            outer.Attachments.Add(CreateOleAttachment(payload));
            outer.Attachments.Add(new EmailAttachment { FileName = "embedded.msg", EmbeddedDocument = embedded });
            using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
            writer.AddItem(writer.AddFolder("OfficeIMO OLE objects"), outer);
            writer.Complete();
        });
    }

    [ScanPstInteropFact]
    public void Generated_pst_with_a_large_contents_table_passes_scanpst() {
        ScanWithoutRepair("large-table", path => WriteContentsStore(path, 1_500));
    }

    [ScanPstInteropFact]
    public void Generated_pst_at_an_exact_contents_matrix_boundary_passes_scanpst() {
        ScanWithoutRepair("exact-row-matrix", path => WriteContentsStore(path, 124));
    }

    [ScanPstInteropFact]
    public void Generated_pst_with_a_file_crossing_the_free_map_passes_scanpst() {
        ScanWithoutRepair("free-map", path => {
            byte[] attachment = Enumerable.Repeat((byte)0x5A, 33 * 1024 * 1024).ToArray();
            var document = new EmailDocument { Subject = "Free Map attachment", MessageClass = "IPM.Note" };
            document.Attachments.Add(new EmailAttachment {
                FileName = "crossing.bin", Content = attachment, Length = attachment.Length
            });
            using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
            writer.AddItem(writer.AddFolder("OfficeIMO Allocation Map"), document);
            writer.Complete();
        });
    }

    [ScanPstInteropFact]
    public void Generated_pst_with_sixty_thousand_contents_rows_passes_scanpst() {
        ScanWithoutRepair("60k-contents", path => WriteContentsStore(path, 60_000),
            scanTimeoutMilliseconds: 180_000);
    }

    private static void WriteContentsStore(string path, int rowCount) {
        using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
        string folder = writer.AddFolder("OfficeIMO Large Table");
        for (int index = 0; index < rowCount; index++) {
            var document = new EmailDocument {
                Subject = $"Large table item {index:D4}",
                MessageClass = "IPM.Note",
                From = new EmailAddress("sender@example.test", "Independent sender")
            };
            document.Body.Text = $"Synthetic table body {index:D4}";
            if (index == rowCount - 1) {
                byte[] content = Encoding.UTF8.GetBytes("Last large-table attachment");
                document.Attachments.Add(new EmailAttachment {
                    FileName = "last-item.txt", Content = content, Length = content.Length
                });
            }
            writer.AddItem(folder, document);
        }
        writer.Complete();
    }

    private static EmailAttachment CreateOleAttachment(byte[] payload) => new EmailAttachment {
        FileName = "object.ole", MapiAttachMethod = 6, Content = payload, Length = payload.Length
    };

    private static void ScanWithoutRepair(string scenario, Action<string> writeStore,
        int scanTimeoutMilliseconds = 60_000) {
        string? scanPst = FindScanPst();
        Assert.False(string.IsNullOrWhiteSpace(scanPst),
            "Microsoft Inbox Repair Tool (SCANPST.EXE) is not installed.");
        string? retainedRoot = Environment.GetEnvironmentVariable("OFFICEIMO_EMAIL_STORE_SCANPST_OUTPUT");
        string outputRoot = string.IsNullOrWhiteSpace(retainedRoot) ? Path.GetTempPath() : retainedRoot!;
        string directory = Path.Combine(outputRoot, string.Concat(
            "officeimo-scanpst-", scenario, "-", Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "generated.pst");
        string scanPath = Path.Combine(directory, "scan-copy.pst");
        string logPath = Path.ChangeExtension(scanPath, ".log");
        bool scanSucceeded = false;
        try {
            writeStore(path);
            File.Copy(path, scanPath);
            byte[] before = ComputeHash(scanPath);
            var start = new ProcessStartInfo {
                FileName = scanPst!,
                Arguments = string.Concat("-file \"", scanPath,
                    "\" -force -silent -no repair -log replace"),
                UseShellExecute = false,
                CreateNoWindow = true
            };
            using (Process? process = Process.Start(start)) {
                Assert.NotNull(process);
                if (!process!.WaitForExit(scanTimeoutMilliseconds)) {
                    string timeout = $"SCANPST did not finish within {scanTimeoutMilliseconds / 1000} seconds. {scanPath}";
                    string? terminationFailure = null;
                    try {
                        process.Kill();
                        if (!process.WaitForExit(5_000)) {
                            terminationFailure = "SCANPST did not exit within five seconds after Kill.";
                        }
                    }
                    catch (InvalidOperationException) {
                        // SCANPST can exit between the timed wait and Kill.
                    }
                    catch (Win32Exception exception) {
                        terminationFailure = $"SCANPST termination failed: {exception.Message}";
                    }
                    Assert.Fail(terminationFailure == null ? timeout : $"{timeout}\n{terminationFailure}");
                }
            }

            byte[] after = ComputeHash(scanPath);
            string version = FileVersionInfo.GetVersionInfo(scanPst!).FileVersion ?? "unknown";
            string? log = File.Exists(logPath) ? File.ReadAllText(logPath, Encoding.Unicode) : null;
            string reportedVersion = log?.Split('\n').Select(line => line.Trim())
                .FirstOrDefault(line => line.StartsWith("Version ", StringComparison.Ordinal)) ?? "Version unreported";
            if (!string.IsNullOrWhiteSpace(retainedRoot)) {
                File.WriteAllLines(Path.Combine(directory, "scan-evidence.txt"), new[] {
                    $"{scanPst} (file {version}; log {reportedVersion})",
                    $"SHA-256 before: {BitConverter.ToString(before).Replace("-", string.Empty)}",
                    $"SHA-256 after:  {BitConverter.ToString(after).Replace("-", string.Empty)}"
                });
            }
            Assert.Equal(before, after);

            Assert.NotNull(log);
            Assert.Contains("Finished Scanning", log, StringComparison.Ordinal);
            string[] findings = log.Split('\n').Where(line => line.Contains("!!") || line.Contains("??") ||
                line.IndexOf("Fatal Error", StringComparison.OrdinalIgnoreCase) >= 0 ||
                line.IndexOf("Start Repairing", StringComparison.OrdinalIgnoreCase) >= 0).ToArray();
            Assert.True(findings.Length == 0,
                $"SCANPST {version} reported {findings.Length} findings. {logPath}\n" +
                string.Join("\n", findings.Take(12)));
            scanSucceeded = true;
        } finally {
            TryDelete(scanPath);
            TryDelete(path);
            if (string.IsNullOrWhiteSpace(retainedRoot)) {
                TryDelete(logPath);
                try {
                    Directory.Delete(directory);
                }
                catch (Exception exception) when (!scanSucceeded &&
                    (exception is IOException or UnauthorizedAccessException)) {
                    // Preserve the scan failure if SCANPST still holds the disposable copy open.
                }
            }
        }
    }

    [OutlookInteropFact]
#if NET5_0_OR_GREATER
    [SupportedOSPlatform("windows")]
#endif
    public void Generated_unicode_pst_can_be_mounted_read_and_removed_by_classic_outlook() {
        string? retainedPath = Environment.GetEnvironmentVariable(
            "OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP_OUTPUT");
        string path = string.IsNullOrWhiteSpace(retainedPath)
            ? Path.Combine(Path.GetTempPath(),
                string.Concat("officeimo-outlook-interop-", Guid.NewGuid().ToString("N"), ".pst"))
            : Path.GetFullPath(retainedPath!);
        Exception? failure = null;
        var thread = new Thread(() => {
            try { RunInterop(path, !string.IsNullOrWhiteSpace(retainedPath)); }
            catch (Exception exception) { failure = exception; }
        }) { IsBackground = true, Name = "OfficeIMO Outlook PST interoperability" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        bool completed = thread.Join(TimeSpan.FromMinutes(2));
        if (!completed && string.IsNullOrWhiteSpace(retainedPath)) TryDelete(path);
        Assert.True(completed,
            "Classic Outlook interoperability did not finish within two minutes.");
        if (failure != null) ExceptionDispatchInfo.Capture(failure).Throw();
    }

#if NET5_0_OR_GREATER
    [SupportedOSPlatform("windows")]
#endif
    private static void RunInterop(string path, bool retainOutput) {
        Type? outlookType = Type.GetTypeFromProgID("Outlook.Application");
        Assert.NotNull(outlookType);

        object? application = null;
        object? nameSpace = null;
        object? stores = null;
        object? store = null;
        object? root = null;
        try {
            WriteInteropStore(path, string.Equals(Environment.GetEnvironmentVariable(
                "OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP_EMPTY"), "1", StringComparison.Ordinal));
            if (retainOutput) {
                File.Copy(path, string.Concat(path, ".before-outlook"), overwrite: true);
            }
            application = Activator.CreateInstance(outlookType);
            Assert.NotNull(application);
            dynamic outlook = application!;
            nameSpace = outlook.GetNamespace("MAPI");
            dynamic mapi = nameSpace!;
            stores = mapi.Stores;
            dynamic outlookStores = stores!;
            int originalStoreCount = outlookStores.Count;
            mapi.AddStoreEx(path, 2); // OlStoreType.olStoreUnicode
            int mountedStoreCount = outlookStores.Count;
            Assert.Equal(originalStoreCount + 1, mountedStoreCount);
            // Stores added through AddStoreEx are appended. Restrict lookup to
            // the newly added range so an unrelated unavailable profile store
            // cannot make this interoperability check fail.
            for (int index = originalStoreCount + 1; index <= mountedStoreCount; index++) {
                dynamic candidate = outlookStores.Item(index);
                if (string.Equals(Convert.ToString(candidate.FilePath), path,
                    StringComparison.OrdinalIgnoreCase)) {
                    store = candidate;
                    break;
                }
                Release(candidate);
            }
            Assert.NotNull(store);
            dynamic mountedStore = store!;
            root = mountedStore.GetRootFolder();
            dynamic mountedRoot = root!;
            if (!string.Equals(Environment.GetEnvironmentVariable(
                "OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP_EMPTY"), "1", StringComparison.Ordinal)) {
                dynamic folderObject = mountedRoot.Folders.Item("OfficeIMO Synthetic");
                Assert.Equal(1, (int)folderObject.Items.Count);
                dynamic item = folderObject.Items.Item(1);
                Assert.Equal("OfficeIMO synthetic interoperability item",
                    Convert.ToString(item.Subject));
                Assert.Contains("OfficeIMO classic Outlook semantic body",
                    Convert.ToString(item.Body), StringComparison.Ordinal);
                Assert.Equal(1, (int)item.Recipients.Count);
                dynamic recipient = item.Recipients.Item(1);
                Assert.Equal("recipient@example.test",
                    Convert.ToString(recipient.Address));
                Assert.Equal(1, (int)item.Attachments.Count);
                dynamic attachment = item.Attachments.Item(1);
                Assert.Equal("outlook-evidence.txt",
                    Convert.ToString(attachment.FileName));
                Release(attachment);
                Release(recipient);
                Release(item);
                Release(folderObject);
            }
            mapi.RemoveStore(mountedRoot);
            Release(root);
            root = null;
        } finally {
            if (root != null && nameSpace != null) {
                try { ((dynamic)nameSpace).RemoveStore((dynamic)root); }
                catch (COMException) { }
            }
            Release(root);
            Release(store);
            Release(stores);
            Release(nameSpace);
            Release(application);
            if (!retainOutput) TryDelete(path);
        }
    }

    private static void TryDelete(string path) {
        try { if (File.Exists(path)) File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private static void WriteInteropStore(string path, bool empty) {
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
            new EmailStorePstWriterOptions { DisplayName = "OfficeIMO Interop" })) {
            if (!empty) {
                string folder = writer.AddFolder("OfficeIMO Synthetic");
                var document = new EmailDocument {
                    Subject = "OfficeIMO synthetic interoperability item",
                    MessageClass = "IPM.Note",
                    From = new EmailAddress("sender@example.test", "OfficeIMO sender")
                };
                document.Body.Text = "OfficeIMO classic Outlook semantic body";
                document.Recipients.Add(new EmailRecipient(EmailRecipientKind.To,
                    new EmailAddress("recipient@example.test", "OfficeIMO recipient")));
                byte[] attachment = Encoding.UTF8.GetBytes(
                    "OfficeIMO classic Outlook attachment evidence");
                document.Attachments.Add(new EmailAttachment {
                    FileName = "outlook-evidence.txt",
                    ContentType = "text/plain",
                    Content = attachment,
                    Length = attachment.LongLength
                });
                writer.AddItem(folder, document);
            }
            writer.Complete();
        }
    }

    internal static string? FindScanPst() {
        string[] roots = {
            Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
            Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
        };
        return roots.Where(root => !string.IsNullOrWhiteSpace(root))
            .Select(root => Path.Combine(root, "Microsoft Office", "root", "Office16", "SCANPST.EXE"))
            .FirstOrDefault(File.Exists);
    }

    private static byte[] ComputeHash(string path) {
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (SHA256 sha256 = SHA256.Create()) return sha256.ComputeHash(stream);
    }

#if NET5_0_OR_GREATER
    [SupportedOSPlatform("windows")]
#endif
    private static void Release(object? value) {
        if (value == null || !Marshal.IsComObject(value)) return;
        try { Marshal.FinalReleaseComObject(value); }
        catch (InvalidComObjectException) { }
    }
}
