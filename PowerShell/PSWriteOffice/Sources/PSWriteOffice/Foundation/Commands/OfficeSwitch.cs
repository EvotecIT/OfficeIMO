using System.Management.Automation;

namespace PSWriteOffice.Foundation;

/// <summary>Preserves the distinction between omission and an explicit false switch.</summary>
public static class OfficeSwitch {
    /// <summary>Returns null for an unbound switch, otherwise its explicit boolean value.</summary>
    public static bool? Get(IDictionary<string, object> boundParameters, string name) {
        ArgumentNullException.ThrowIfNull(boundParameters);
        if (!boundParameters.TryGetValue(name, out object? value)) return null;
        return LanguagePrimitives.IsTrue(value);
    }
    /// <summary>
    /// Sets the loss policy only when the caller used -AllowLoss. Setting the default again would look like a choice of the caller,
    /// and mail options treat a chosen Fail more strictly than the default.
    /// </summary>
    internal static void ApplyLossPolicy(IDictionary<string, object> boundParameters, OfficeIMO.OfficeOutputOptions options) {
        if (Get(boundParameters, "AllowLoss") is bool allow)
            options.LossPolicy = allow ? OfficeIMO.OfficeLossPolicy.Report : OfficeIMO.OfficeLossPolicy.Fail;
    }
    /// <summary>Applies a NoFeature switch to a feature that is enabled by default; NoFeature:$false keeps it enabled.</summary>
    public static bool Enabled(IDictionary<string, object> boundParameters, string feature) => !(Get(boundParameters, "No" + feature) ?? false);
}
