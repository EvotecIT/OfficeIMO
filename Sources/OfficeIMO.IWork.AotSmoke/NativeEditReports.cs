using OfficeIMO.IWork;

internal static class NativeEditReports {
    /// <summary>Encodes the edits through the public API and returns the native report that <c>OnReport</c> received.</summary>
    internal static byte[] SaveWithReport(this IWorkNativeEditSession edit, out IWorkNativeSaveReport report, IWorkNativeSaveOptions? options = null) {
        IWorkNativeSaveReport? received = null;
        options = options?.Clone() ?? new IWorkNativeSaveOptions();
        options.OnReport = r => received = (IWorkNativeSaveReport)r;
        byte[] bytes = edit.ToBytes(options);
        report = received!;
        return bytes;
    }
}
