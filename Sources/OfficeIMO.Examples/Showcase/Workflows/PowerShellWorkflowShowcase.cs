using System.Diagnostics;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Writes the PowerShell versions of the walkthroughs with the PSWriteOffice module of this checkout.</summary>
internal static class PowerShellWorkflowShowcase {
    internal static void Run(string documentsRoot) {
        var start = new ProcessStartInfo("pwsh") { UseShellExecute = false };
        foreach (string argument in new[] {
            "-NoProfile", "-NonInteractive", "-File", FindScript(),
            "-OutputRoot", Path.Combine(documentsRoot, "WorkflowsPowerShell"),
#if DEBUG
            "-Configuration", "Debug"
#else
            "-Configuration", "Release"
#endif
        }) start.ArgumentList.Add(argument);

        using Process process = Process.Start(start) ?? throw new InvalidOperationException("PowerShell 7 did not start.");
        process.WaitForExit();
        if (process.ExitCode != 0) throw new InvalidOperationException("The PowerShell walkthroughs failed with exit code " + process.ExitCode + ".");
    }

    private static string FindScript() {
        for (DirectoryInfo? folder = new(AppContext.BaseDirectory); folder is not null; folder = folder.Parent) {
            string script = Path.Combine(folder.FullName, "Website", "scripts", "Build-ShowcasePowerShell.ps1");
            if (File.Exists(script)) return script;
        }
        throw new FileNotFoundException("Build-ShowcasePowerShell.ps1 was not found above " + AppContext.BaseDirectory);
    }
}
