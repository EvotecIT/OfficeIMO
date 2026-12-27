using System.Linq;
using System.Management.Automation;
using System.Threading;
using OfficeIMO;
using OfficeIMO.BrowserData;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Error filter and findings shared by the browser commands.</summary>
internal static class OfficeBrowserSupport {
    internal const string PathSet = "Path", LiteralPathSet = "LiteralPath", ProfileSet = "Profile", BackupProfileSet = "BackupProfile";

    /// <summary>Whether an error is about the item, and not one of the pipeline.</summary>
    internal static bool IsItemError(Exception error) =>
        error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException or InvalidOperationException;

    /// <summary>Writes what the library found: anything that needs attention as a warning, the rest as verbose output.</summary>
    internal static void WriteFindings(this Cmdlet cmdlet, IEnumerable<OfficeDiagnostic> diagnostics, string? source = null) {
        foreach (OfficeDiagnostic diagnostic in diagnostics) {
            string message = (source == null ? string.Empty : source + ": ") + diagnostic.Message;
            if (message.Any(char.IsControl))
                message = new string(message.Select(c => char.IsControl(c) ? ' ' : c).ToArray());
            if (diagnostic.Severity == OfficeDiagnosticSeverity.Information) cmdlet.WriteVerbose(message);
            else cmdlet.WriteWarning(message);
        }
    }

    /// <summary>Names a profile in messages.</summary>
    internal static string Label(BrowserKind browser, string name) => browser + " profile \"" + name + "\"";
}

/// <summary>Base of the browser commands that read, with cancellation.</summary>
public abstract class OfficeBrowserCmdlet : OfficeCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();

    private protected CancellationToken Token => _stop.Token;

    /// <summary>Runs work on one input and reports its failure without stopping the pipeline.</summary>
    private protected void ForItem(string errorCode, object input, Action action) {
        try {
            action();
        } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
        } catch (Exception error) when (OfficeBrowserSupport.IsItemError(error)) {
            ItemError(error, errorCode, input);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Releases the cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
