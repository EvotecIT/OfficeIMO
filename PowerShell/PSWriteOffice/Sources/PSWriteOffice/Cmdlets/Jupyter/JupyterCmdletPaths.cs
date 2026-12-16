using System.Management.Automation;

namespace PSWriteOffice.Cmdlets.Jupyter;

internal static class JupyterCmdletPaths {
    internal static void RequireJupyterDestination(string path) {
        if (!string.Equals(Path.GetExtension(path), ".ipynb", StringComparison.OrdinalIgnoreCase))
            throw new PSArgumentException("The native notebook destination must end in .ipynb. Use Convert-OfficeDocument for other formats.");
    }
}
