using System.Linq;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

internal static class EmailLoadWarnings {
    /// <summary>Warns about parts that could not be read, so a damaged file is noticed without a report variable.</summary>
    internal static void WriteLoadWarnings(this PSCmdlet cmdlet, string path, OfficeConversionReport? report) {
        if (report is not EmailLoadReport load) return;
        foreach (EmailDiagnostic diagnostic in load.NativeDiagnostics.Where(item => item.Severity == OfficeDiagnosticSeverity.Error)) {
            string location = diagnostic.Location == null ? string.Empty : $" ({diagnostic.Location})";
            cmdlet.WriteWarning($"{path}: {diagnostic.Code}: {diagnostic.Message}{location}");
        }
    }
}
