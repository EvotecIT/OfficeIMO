using System.Runtime.InteropServices;
#if NET5_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Email.Store.Tests;

public sealed class EnvironmentFactAttribute : FactAttribute {
    public EnvironmentFactAttribute(string variableName, string? expectedValue = null,
        bool requireDirectory = false) {
        string? value = Environment.GetEnvironmentVariable(variableName);
        bool available = expectedValue == null
            ? !string.IsNullOrWhiteSpace(value)
            : string.Equals(value, expectedValue, StringComparison.Ordinal);
        if (available && requireDirectory) available = Directory.Exists(value);
        if (!available) {
            Skip = expectedValue == null
                ? string.Concat("Set ", variableName, " to run this opt-in test.")
                : string.Concat("Set ", variableName, "=", expectedValue,
                    " to run this opt-in test.");
        }
    }
}

public sealed class OutlookInteropFactAttribute : FactAttribute {
    public OutlookInteropFactAttribute() {
        if (!string.Equals(Environment.GetEnvironmentVariable(
            "OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP"), "1", StringComparison.Ordinal)) {
            Skip = "Set OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP=1 to run classic Outlook interoperability.";
        } else if (!IsWindowsPlatform()) {
            Skip = "Classic Outlook interoperability requires Windows.";
        } else {
            if (GetOutlookApplicationTypeOnWindows() == null) {
                Skip = "Classic Outlook is not registered on this machine.";
            } else {
                string? executable = Microsoft.Win32.Registry.GetValue(
                    @"HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
                    string.Empty, null) as string;
                if (string.IsNullOrWhiteSpace(executable) || !File.Exists(executable)) {
                    Skip = "A classic Outlook executable is not installed on this machine.";
                }
            }
        }
    }

#if NET5_0_OR_GREATER
    [SupportedOSPlatformGuard("windows")]
#endif
    private static bool IsWindowsPlatform() =>
        RuntimeInformation.IsOSPlatform(OSPlatform.Windows);

#if NET5_0_OR_GREATER
    [SupportedOSPlatform("windows")]
#endif
    private static Type? GetOutlookApplicationTypeOnWindows() =>
        Type.GetTypeFromProgID("Outlook.Application");
}

public sealed class ScanPstInteropFactAttribute : FactAttribute {
    public ScanPstInteropFactAttribute(bool allowOutlookOptIn = false, bool largeStore = false) {
        string optIn = largeStore ? "OFFICEIMO_EMAIL_STORE_SCANPST_LARGE_INTEROP" : "OFFICEIMO_EMAIL_STORE_SCANPST_INTEROP";
        if (!string.Equals(Environment.GetEnvironmentVariable(optIn), "1", StringComparison.Ordinal) &&
            !(allowOutlookOptIn && string.Equals(Environment.GetEnvironmentVariable("OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP"),
                "1", StringComparison.Ordinal))) {
            Skip = $"Set {optIn}=1 to run the Windows scan-only test.";
        } else if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            Skip = "SCANPST requires Windows.";
        } else if (OutlookPstWriterInteropTests.FindScanPst() == null) {
            Skip = "Microsoft Inbox Repair Tool (SCANPST.EXE) is not installed.";
        }
    }
}

public sealed class LibPffInteropFactAttribute : FactAttribute {
    public LibPffInteropFactAttribute() {
        string? executable = Environment.GetEnvironmentVariable("OFFICEIMO_EMAIL_STORE_PFFINFO");
        string? wslDistribution = Environment.GetEnvironmentVariable("OFFICEIMO_EMAIL_STORE_LIBPFF_WSL");
        if (string.IsNullOrWhiteSpace(executable) && string.IsNullOrWhiteSpace(wslDistribution)) {
            Skip = "Set OFFICEIMO_EMAIL_STORE_PFFINFO or OFFICEIMO_EMAIL_STORE_LIBPFF_WSL to run libpff interoperability.";
        } else if (Path.IsPathRooted(executable) && !File.Exists(executable)) {
            Skip = "OFFICEIMO_EMAIL_STORE_PFFINFO does not name an existing pffinfo executable.";
        } else if (!string.IsNullOrWhiteSpace(wslDistribution) &&
            !RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            Skip = "OFFICEIMO_EMAIL_STORE_LIBPFF_WSL is supported by the Windows test host only.";
        }
    }
}
