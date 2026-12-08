namespace OfficeIMO.Pdf;

public sealed partial class PdfLoadOptions {
    /// <summary>Snapshots all load settings and resource limits. The caller-supplied AES provider and public-key decryption options are retained.</summary>
    public PdfLoadOptions Clone() => Snapshot(null, null, includeInput: true);

    /// <summary>Copies the complete policy, optionally tightening its input ceiling and overriding the open password.</summary>
    /// <remarks>A larger input ceiling does not relax this policy. A null password retains the existing password.</remarks>
    public PdfLoadOptions Clone(long? maximumInputBytes, string? passwordOverride) =>
        Snapshot(maximumInputBytes.HasValue ? System.Math.Min(Limits.MaxInputBytes, maximumInputBytes.Value) : (long?)null, passwordOverride, includeInput: true);

    internal PdfLoadOptions Snapshot(long? maximumInputBytes, string? passwordOverride, PdfPermissionPolicy? permissionPolicyOverride = null,
        bool? includeImagesOverride = null, bool? includeFormWidgetsOverride = null, bool includeInput = false) {
        PdfLoadOptions effective = Resolve(this);
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = includeImagesOverride ?? effective.IncludeImages,
            IncludeFormWidgets = includeFormWidgetsOverride ?? effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelection = effective.PageSelection,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits.CloneWithMaximumInputBytes(maximumInputBytes),
            Password = passwordOverride ?? effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = permissionPolicyOverride ?? effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism,
            InputMode = includeInput ? effective.InputMode : PdfInputMode.Buffered,
            InputLength = includeInput ? effective.InputLength : null
        };
    }
}
