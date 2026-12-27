#pragma warning disable CA1416 // Each test checks the system it runs on.
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class OfficeFileWriteTests : IDisposable {
    private static readonly bool Windows = RuntimeInformation.IsOSPlatform(OSPlatform.Windows);
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-write-" + Guid.NewGuid().ToString("N"));
    private readonly string _path;

    public OfficeFileWriteTests() {
        Directory.CreateDirectory(_root);
        _path = Path.Combine(_root, "state.json");
    }

    public void Dispose() => Directory.Delete(_root, recursive: true);

    private Task<string> Save(string text, bool asynchronous, OfficeFileWriteOptions? options = null, CancellationToken token = default) =>
        asynchronous ? OfficeFile.WriteAllTextAsync(_path, text, options, token) : Task.Run(() => OfficeFile.WriteAllText(_path, text, options, token));

    private FileStream HoldOpen() => new(_path, FileMode.Open, FileAccess.Read, FileShare.Read);

    private void AssertOnlyFileIs(string text) {
        Assert.Equal(text, File.ReadAllText(_path));
        Assert.Equal(new[] { _path }, Directory.GetFileSystemEntries(_root));
    }

    [Fact]
    public async Task ReadersFindACompleteFileWhileItIsReplaced() {
        string first = new('a', 8192), second = new('b', 8192);
        File.WriteAllText(_path, first);
        using var stop = new CancellationTokenSource();
        Task<(int Reads, int Unavailable)> reader = Task.Factory.StartNew(() => {
            int reads = 0, unavailable = 0;
            while (!stop.IsCancellationRequested) {
                try {
                    using var stream = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                    string text = new StreamReader(stream).ReadToEnd();
                    Assert.True(text == first || text == second, "A reader saw incomplete content.");
                    reads++;
                } catch (IOException) {
                    unavailable++;
                }
            }
            return (reads, unavailable);
        }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);

        try {
            for (int i = 0; i < 300 && !reader.IsCompleted; i++)
                OfficeFile.WriteAllText(_path, i % 2 == 0 ? second : first, new OfficeFileWriteOptions { FlushToDisk = false });
        } finally {
            stop.Cancel();
        }
        (int reads, int unavailable) = await reader;
        Assert.True(reads > 0);
        // A replacement made of several steps leaves the name empty many times in 300 saves. Windows itself can miss an open very rarely.
        Assert.InRange(unavailable, 0, 2);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AFileOpenElsewhereIsReplacedOnceItIsClosed(bool asynchronous) {
        if (!Windows) return;
        File.WriteAllText(_path, "old");
        Task<string> save;
        using (HoldOpen()) {
            save = Save("new", asynchronous, new OfficeFileWriteOptions { LockTimeout = TimeSpan.FromSeconds(30) });
            await Task.Delay(300);
            Assert.False(save.IsCompleted);
        }

        Assert.Equal(_path, await save);
        AssertOnlyFileIs("new");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AFileThatStaysOpenIsNamedAndKept(bool asynchronous) {
        if (!Windows) return;
        File.WriteAllText(_path, "old");
        using (HoldOpen()) {
            var error = await Assert.ThrowsAsync<OfficeFileInUseException>(() =>
                Save("new", asynchronous, new OfficeFileWriteOptions { LockTimeout = TimeSpan.Zero }));
            Assert.Equal(_path, error.Path);
            Assert.Contains(_path, error.Message);
        }
        AssertOnlyFileIs("old");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CancelingStopsTheWaitForAnOpenFile(bool asynchronous) {
        if (!Windows) return;
        File.WriteAllText(_path, "old");
        using (HoldOpen()) {
            using var cancel = new CancellationTokenSource();
            Task<string> save = Save("new", asynchronous, new OfficeFileWriteOptions { LockTimeout = Timeout.InfiniteTimeSpan }, cancel.Token);
            await Task.Delay(200);
            Assert.False(save.IsCompleted);
            cancel.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => save);
        }
        AssertOnlyFileIs("old");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AReplacedFileKeepsItsDetails(bool downloadMark) {
        if (!Windows) return;
        var created = new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        File.WriteAllText(_path, "old");
        string mark = OfficeIMO.Core.Internal.OfficeTemporaryFile.ToExtendedPath(_path) + ":Zone.Identifier";
        if (downloadMark) Assert.True(SetStream(mark, "[ZoneTransfer]"));
        File.SetCreationTimeUtc(_path, created);
        File.SetAttributes(_path, FileAttributes.Hidden);
        FileSecurity access = Access(_path);
        access.SetAccessRuleProtection(isProtected: true, preserveInheritance: true);
        access.AddAccessRule(new FileSystemAccessRule(new SecurityIdentifier("S-1-5-20"), FileSystemRights.Read, AccessControlType.Allow));
        new FileInfo(_path).SetAccessControl(access);
        string expected = Access(_path).GetSecurityDescriptorSddlForm(AccessControlSections.Access);

        OfficeFile.WriteAllText(_path, "new");

        AssertOnlyFileIs("new");
        Assert.Equal(created, File.GetCreationTimeUtc(_path));
        Assert.True((File.GetAttributes(_path) & FileAttributes.Hidden) != 0);
        Assert.Equal(expected, Access(_path).GetSecurityDescriptorSddlForm(AccessControlSections.Access));
        Assert.Equal(downloadMark, GetFileAttributes(mark) != uint.MaxValue);
    }

    [Theory]
    [InlineData(OfficeFileConflictPolicy.Replace, false)]
    [InlineData(OfficeFileConflictPolicy.Replace, true)]
    [InlineData(OfficeFileConflictPolicy.Fail, false)]
    [InlineData(OfficeFileConflictPolicy.Rename, true)]
    public void OwnerOnlyClosesTheFileToOtherAccounts(OfficeFileConflictPolicy conflict, bool existing) {
        if (existing) File.WriteAllText(_path, "old");

        string written = OfficeFile.WriteAllText(_path, "secret", new OfficeFileWriteOptions { FileConflict = conflict, OwnerOnly = true });

        Assert.Equal("secret", File.ReadAllText(written));
        if (Windows) {
            // Owner rights, SYSTEM and administrators.
            var allowed = new[] { "S-1-3-4", "S-1-5-18", "S-1-5-32-544" };
            foreach (FileSystemAccessRule rule in Access(written).GetAccessRules(true, true, typeof(SecurityIdentifier)))
                Assert.Contains(rule.IdentityReference.Value, allowed);
        }
#if NET6_0_OR_GREATER
        else Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite, File.GetUnixFileMode(written));
#endif
    }

    [Fact]
    public void AFailedOwnerOnlyWriteKeepsTheOldFilesAccess() {
        if (!Windows) return;
        File.WriteAllText(_path, "old");
        Assert.True(SetStream(OfficeIMO.Core.Internal.OfficeTemporaryFile.ToExtendedPath(_path) + ":Zone.Identifier", "[ZoneTransfer]"));
        string expected = Access(_path).GetSecurityDescriptorSddlForm(AccessControlSections.Access);
        var options = new OfficeFileWriteOptions { OwnerOnly = true, LockTimeout = TimeSpan.Zero };

        using (HoldOpen()) Assert.Throws<OfficeFileInUseException>(() => OfficeFile.WriteAllText(_path, "secret", options));

        AssertOnlyFileIs("old");
        Assert.Equal(expected, Access(_path).GetSecurityDescriptorSddlForm(AccessControlSections.Access));

        OfficeFile.WriteAllText(_path, "secret", options);
        Assert.True(Access(_path).AreAccessRulesProtected);
    }

    [Fact]
    public async Task MissingRightsAreNotMistakenForAFileInUse() {
        if (!Windows) return;
        File.WriteAllText(_path, "old");
        SecurityIdentifier user = WindowsIdentity.GetCurrent().User!;
        var denyFile = new FileSystemAccessRule(user, FileSystemRights.Delete, AccessControlType.Deny);
        var denyFolder = new FileSystemAccessRule(user, FileSystemRights.DeleteSubdirectoriesAndFiles, AccessControlType.Deny);
        var folder = new DirectoryInfo(_root);
        FileSecurity fileAccess = Access(_path);
        DirectorySecurity folderAccess = folder.GetAccessControl(AccessControlSections.Access);
        fileAccess.AddAccessRule(denyFile);
        folderAccess.AddAccessRule(denyFolder);
        new FileInfo(_path).SetAccessControl(fileAccess);
        folder.SetAccessControl(folderAccess);
        try {
            // This reader allows the file to be replaced.
            using var reader = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            using var giveUp = new CancellationTokenSource(TimeSpan.FromSeconds(20));
            await Assert.ThrowsAsync<UnauthorizedAccessException>(() =>
                Save("new", asynchronous: true, new OfficeFileWriteOptions { LockTimeout = Timeout.InfiniteTimeSpan }, giveUp.Token));
        } finally {
            folderAccess.RemoveAccessRule(denyFolder);
            folder.SetAccessControl(folderAccess);
            fileAccess.RemoveAccessRule(denyFile);
            new FileInfo(_path).SetAccessControl(fileAccess);
        }
        AssertOnlyFileIs("old");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AWriterMayCloseTheStream(bool asynchronous) {
        void WriteAndClose(Stream stream) {
            using var writer = new StreamWriter(stream, new UTF8Encoding(false));
            writer.Write("complete");
        }

        if (asynchronous) await OfficeFile.WriteAsync(_path, (stream, _) => { WriteAndClose(stream); return Task.CompletedTask; });
        else OfficeFile.Write(_path, WriteAndClose);

        AssertOnlyFileIs("complete");
    }

    [Fact]
    public void TextIsWrittenAsUtf8WithoutAByteOrderMark() {
        string path = Path.Combine(_root, "new folder", "zażółć.txt");

        Assert.Equal(path, OfficeFile.WriteAllText(path, "Zażółć"));

        Assert.Equal(new UTF8Encoding(false).GetBytes("Zażółć"), File.ReadAllBytes(path));
    }

    private static FileSecurity Access(string path) => new FileInfo(path).GetAccessControl(AccessControlSections.Access);

    // .NET Framework's file APIs refuse stream names.
    private static bool SetStream(string path, string text) {
        using Microsoft.Win32.SafeHandles.SafeFileHandle handle = CreateFile(path, 0x40000000, 0, IntPtr.Zero, 2, 0x80, IntPtr.Zero);
        if (handle.IsInvalid) return false;
        using var stream = new FileStream(handle, FileAccess.Write);
        byte[] bytes = Encoding.ASCII.GetBytes(text);
        stream.Write(bytes, 0, bytes.Length);
        return true;
    }

    [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern Microsoft.Win32.SafeHandles.SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security,
        uint creation, uint flags, IntPtr template);

    [DllImport("kernel32.dll", EntryPoint = "GetFileAttributesW", CharSet = CharSet.Unicode)]
    private static extern uint GetFileAttributes(string path);
}
