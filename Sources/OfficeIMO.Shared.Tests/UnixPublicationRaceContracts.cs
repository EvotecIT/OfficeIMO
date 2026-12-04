#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class UnixPublicationRaceContracts {
    internal const string ProbeVariable = "OFFICEIMO_UNIX_PUBLICATION_PROBE";
    private const int CompetingFileCreated = 1;
    private const int LinkAttempted = 2;
    private const int CleanupFailedOnce = 4;
    private const int CleanupRetried = 8;

    private enum ProbeMode {
        ExclusiveCollision,
        HardLinkCollision,
        RenameOnlyMount,
        RetryHardLinkCleanup,
        DenyHardLinkCleanup
    }

    // This suite runs in its own test process so the Core resolver cannot affect other tests.
    private static readonly Lazy<WatchPublication> Probe = new(LoadProbe);

    [LinuxPublicationProbeTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void FileCreatedAtExclusiveRenameSurvivesPublication(bool forceHardLinkFallback) {
        ProbeMode mode = forceHardLinkFallback ? ProbeMode.HardLinkCollision : ProbeMode.ExclusiveCollision;
        var result = Publish(mode);

        Assert.Equal(new byte[] { 13 }, result.Bytes);
        Assert.IsType<IOException>(result.Failure);
        Assert.True(result.OnlyDestination);
        Assert.Equal(CompetingFileCreated | (forceHardLinkFallback ? LinkAttempted : 0), result.Observations);
    }

    [LinuxPublicationProbeTheory]
    [InlineData(true)]
    [InlineData(false)]
    public void FirstSavePublishesStagedFileAndRemovesItsOldName(bool renameOnlyMount) {
        ProbeMode mode = renameOnlyMount ? ProbeMode.RenameOnlyMount : ProbeMode.RetryHardLinkCleanup;
        var result = Publish(mode);

        Assert.Null(result.Failure);
        Assert.Equal(new byte[] { 42 }, result.Bytes);
        Assert.True(result.OnlyDestination, "The staging name remained after publication.");
        Assert.True(result.PreservedIdentity, "Publication must keep the staging file's identity.");
        Assert.Equal(LinkAttempted | (renameOnlyMount ? 0 : CleanupFailedOnce | CleanupRetried), result.Observations);
    }

    [LinuxPublicationProbeTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReportsPublishedFileWhenStagingRemovalIsDenied(bool failIfExists) {
        var policy = failIfExists ? OfficeFileCommit.ConflictPolicy.FailIfExists : OfficeFileCommit.ConflictPolicy.Replace;
        PublicationResult result = Publish(ProbeMode.DenyHardLinkCleanup, policy);

        Assert.Equal(new byte[] { 42 }, result.Bytes);
        Assert.True(result.PreservedIdentity);
        var error = Assert.IsType<OfficeFilePublicationCleanupException>(result.Failure);
        Assert.Equal(result.TargetPath, error.DestinationPath);
        Assert.Equal(result.StagingPath, error.StagingPath);
        Assert.Equal(13, Assert.IsType<System.ComponentModel.Win32Exception>(error.InnerException).NativeErrorCode);
        Assert.Equal(LinkAttempted, result.Observations);
    }

    private static PublicationResult Publish(ProbeMode mode, OfficeFileCommit.ConflictPolicy? policy = null) {
        WatchPublication watch = Probe.Value;
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-publication-race-" + Guid.NewGuid().ToString("N"));
        string target = Path.Combine(directory, "destination.bin");
        Directory.CreateDirectory(directory);
        IntPtr targetName = Marshal.StringToCoTaskMemUTF8(target);
        try {
            Assert.Equal(0, watch(targetName, (int)mode));
            string? stagingIdentity = null;
            string? stagingPath = null;
            OfficeFileCommit.ConflictPolicy conflictPolicy = policy ?? (mode is ProbeMode.ExclusiveCollision or ProbeMode.HardLinkCollision
                ? OfficeFileCommit.ConflictPolicy.FailIfExists
                : OfficeFileCommit.ConflictPolicy.Replace);
            Exception? failure = Record.Exception(() => OfficeFileCommit.WriteAtomically(target, stream => {
                stagingPath = Assert.Single(Directory.GetFileSystemEntries(directory));
                stagingIdentity = OfficePathIdentity.GetPhysicalIdentityKey(target, ((FileStream)stream).SafeFileHandle);
                stream.WriteByte(42);
            }, conflictPolicy: conflictPolicy));
            int observations = watch(IntPtr.Zero, 0);
            byte[]? bytes = File.Exists(target) ? File.ReadAllBytes(target) : null;
            bool onlyDestination = Directory.GetFileSystemEntries(directory).SequenceEqual(new[] { target });
            bool preservedIdentity = bytes != null && OfficePathIdentity.GetPhysicalIdentityKey(target) == stagingIdentity;
            return new PublicationResult(bytes, failure, onlyDestination, preservedIdentity, observations, target, stagingPath);
        } finally {
            watch(IntPtr.Zero, 0);
            Marshal.FreeCoTaskMem(targetName);
            Directory.Delete(directory, recursive: true);
        }
    }

    private sealed record PublicationResult(byte[]? Bytes, Exception? Failure, bool OnlyDestination,
        bool PreservedIdentity, int Observations, string TargetPath, string? StagingPath);

    private static WatchPublication LoadProbe() {
        IntPtr shim = NativeLibrary.Load(Environment.GetEnvironmentVariable(ProbeVariable)!);
        NativeLibrary.SetDllImportResolver(typeof(OfficeFileCommit).Assembly,
            (library, _, _) => library == "libc" ? shim : IntPtr.Zero);
        return Marshal.GetDelegateForFunctionPointer<WatchPublication>(
            NativeLibrary.GetExport(shim, "officeimo_watch_publication"));
    }

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate int WatchPublication(IntPtr destination, int mode);
}

internal sealed class LinuxPublicationProbeTheoryAttribute : TheoryAttribute {
    public LinuxPublicationProbeTheoryAttribute() {
        if (!OperatingSystem.IsLinux() ||
            string.IsNullOrEmpty(Environment.GetEnvironmentVariable(UnixPublicationRaceContracts.ProbeVariable))) {
            Skip = "Requires the native Linux publication probe in an isolated test process.";
        }
    }
}
#endif
