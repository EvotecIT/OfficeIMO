namespace OfficeIMO.Pdf;

public sealed partial class PdfLoadOptions {
    /// <summary>Copies all load settings and resource limits without checking them; loading checks them. The caller-supplied AES provider and public-key decryption options are retained.</summary>
    public PdfLoadOptions Clone() => Copy(Limits?.Clone()!, null, null, null, null, includeInput: true);

    /// <summary>Copies the complete policy, optionally tightening its input ceiling and overriding the open password.</summary>
    /// <remarks>A larger input ceiling does not relax this policy. A null password retains the existing password.</remarks>
    public PdfLoadOptions Clone(long? maxInputBytes, string? passwordOverride) =>
        Snapshot(maxInputBytes.HasValue ? System.Math.Min(Limits.MaxInputBytes, maxInputBytes.Value) : (long?)null, passwordOverride, includeInput: true);

    internal PdfLoadOptions Snapshot(long? maximumInputBytes, string? passwordOverride, PdfPermissionPolicy? permissionPolicyOverride = null,
        bool? includeImagesOverride = null, bool? includeFormWidgetsOverride = null, bool includeInput = false) {
        Resolve(this);
        return Copy(Limits.CloneWithMaximumInputBytes(maximumInputBytes), passwordOverride, permissionPolicyOverride,
            includeImagesOverride, includeFormWidgetsOverride, includeInput);
    }

    /// <summary>These options for a document that was read with <paramref name="loadedObjects"/> objects.</summary>
    internal PdfLoadOptions WithLoadedObjects(int loadedObjects) {
        PdfReadLimits limits = Limits.WithLoadedObjects(loadedObjects);
        return ReferenceEquals(limits, Limits) ? this : Copy(limits, null, null, null, null, includeInput: true);
    }

    private PdfLoadOptions Copy(PdfReadLimits limits, string? passwordOverride, PdfPermissionPolicy? permissionPolicyOverride,
        bool? includeImagesOverride, bool? includeFormWidgetsOverride, bool includeInput) {
        return new PdfLoadOptions {
            OnReport = includeInput ? OnReport : null,
            ParsingMode = ParsingMode,
            Profile = Profile,
            IncludeImages = includeImagesOverride ?? IncludeImages,
            IncludeFormWidgets = includeFormWidgetsOverride ?? IncludeFormWidgets,
            RecoverDecodableTextForInspection = RecoverDecodableTextForInspection,
            PageSelector = PageSelector,
            LayoutOptions = LayoutOptions == null ? null! : CloneLayoutOptions(LayoutOptions),
            Pipeline = ClonePipelineOptions(Pipeline),
            Limits = limits,
            Password = passwordOverride ?? Password,
            AesCryptographyProvider = AesCryptographyProvider,
            PublicKeyDecryption = PublicKeyDecryption,
            PermissionPolicy = permissionPolicyOverride ?? PermissionPolicy,
            PreferToUnicode = PreferToUnicode,
            UseWinAnsiFallback = UseWinAnsiFallback,
            AdjustKerningFromTJ = AdjustKerningFromTJ,
            IncludeArtifactText = IncludeArtifactText,
            MaxDegreeOfParallelism = MaxDegreeOfParallelism,
            InputMode = includeInput ? InputMode : PdfInputMode.Buffered,
            InputLength = includeInput ? InputLength : null
        };
    }
}
