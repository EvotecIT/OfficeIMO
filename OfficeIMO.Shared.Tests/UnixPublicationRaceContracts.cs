#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class UnixPublicationRaceContracts {
    internal const string ProbeVariable = "OFFICEIMO_UNIX_PUBLICATION_PROBE";
    private const int CompetingFileCreated = 1;
    private const int LinkAttempted = 2;

    // This suite runs in its own test process so the Core resolver cannot affect other tests.
    private static readonly Lazy<WatchPublication> Probe = new(LoadProbe);

    [LinuxPublicationProbeTheory]
    [InlineData(false)]
    [InlineData(true)]
    public void FileCreatedAtExclusiveRenameSurvivesPublication(bool forceHardLinkFallback) {
        WatchPublication watch = Probe.Value;
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-publication-race-" + Guid.NewGuid().ToString("N"));
        string target = Path.Combine(directory, "destination.bin");
        byte[] staged = { 42 };
        byte[] competing = { 13 };
        Directory.CreateDirectory(directory);
        IntPtr targetName = Marshal.StringToCoTaskMemUTF8(target);
        try {
            Assert.Equal(0, watch(targetName, forceHardLinkFallback ? 1 : 0));
            Exception? failure = Record.Exception(() => OfficeFileCommit.WriteAtomically(target,
                stream => stream.Write(staged, 0, staged.Length),
                conflictPolicy: OfficeFileCommit.ConflictPolicy.FailIfExists));
            int observations = watch(IntPtr.Zero, 0);

            Assert.Equal(competing, File.ReadAllBytes(target));
            Assert.IsType<IOException>(failure);
            Assert.Equal(target, Assert.Single(Directory.GetFileSystemEntries(directory)));
            Assert.Equal(CompetingFileCreated | (forceHardLinkFallback ? LinkAttempted : 0), observations);
        } finally {
            watch(IntPtr.Zero, 0);
            Marshal.FreeCoTaskMem(targetName);
            Directory.Delete(directory, recursive: true);
        }
    }

    private static WatchPublication LoadProbe() {
        IntPtr shim = NativeLibrary.Load(Environment.GetEnvironmentVariable(ProbeVariable)!);
        NativeLibrary.SetDllImportResolver(typeof(OfficeFileCommit).Assembly,
            (library, _, _) => library == "libc" ? shim : IntPtr.Zero);
        return Marshal.GetDelegateForFunctionPointer<WatchPublication>(
            NativeLibrary.GetExport(shim, "officeimo_watch_publication"));
    }

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate int WatchPublication(IntPtr destination, int forceHardLinkFallback);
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
