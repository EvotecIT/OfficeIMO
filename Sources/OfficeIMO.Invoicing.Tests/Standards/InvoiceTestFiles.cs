namespace OfficeIMO.Invoicing.Validation.Tests;

/// <summary>Unix permission steps for the fake rule runners; .NET Framework runs only on Windows, where they don't apply.</summary>
internal static class InvoiceTestFiles {
    internal static void MakeOwnerExecutable(string path) {
#if NET8_0_OR_GREATER
        if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(path, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
#endif
    }

    internal static void AssertOwnerOnly(string directory) {
#if NET8_0_OR_GREATER
        if (!OperatingSystem.IsWindows()) Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute, File.GetUnixFileMode(directory));
#endif
    }
}
