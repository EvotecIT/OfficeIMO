using OfficeIMO.Security;

namespace OfficeIMO.Pdf;

/// <summary>
/// Options for controlling PDF reading/decoding behavior.
/// </summary>
public sealed partial class PdfLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Creates default read settings with an independent limits graph.</summary>
    internal static PdfLoadOptions Default => new PdfLoadOptions();

    /// <summary>
    /// Creates strict parsing settings with bounded budgets for documents from outside. Single-object size and token
    /// count, and content operations and operands keep tighter limits here than the defaults, which are sized for valid
    /// real-world files.
    /// </summary>
    public static PdfLoadOptions UntrustedDefaults => new PdfLoadOptions {
        ParsingMode = PdfParsingMode.Strict,
        Limits = new PdfReadLimits {
            MaxInputBytes = 64L * 1024L * 1024L,
            MaxIndirectObjects = 100_000,
            MaxRawStreamBytes = 32 * 1024 * 1024,
            MaxDecodedStreamBytes = 64 * 1024 * 1024,
            MaxTotalDecodedStreamBytes = 128L * 1024L * 1024L,
            MaxObjectCharacters = 1_000_000,
            MaxTokensPerObject = 100_000,
            MaxContentOperations = 1_000_000,
            MaxClippingIntersectionWorkPerPage = PdfPageClipPath.MaximumClippingIntersectionWork,
            MaxContentOperands = 1_000_000,
            MaxTextSearchMatches = 100_000,
            MaxPositionedTextCharactersPerPage = 100_000,
            MaxPositionedTextWorkCharactersPerPage = 100_000,
            MaxPositionedTextProjectionCharactersPerPage = 1_000_000
        }
    };

    /// <summary>Structural parsing policy. Lenient recovery is the compatibility default and always produces a repair report.</summary>
    public PdfParsingMode ParsingMode { get; set; } = PdfParsingMode.Lenient;

    /// <summary>Resource budgets for object scanning and raw stream allocation.</summary>
    public PdfReadLimits Limits {
        get => _limits;
        set {
            if (value != null && _maxInputBytes is long maxInputBytes && value.MaxInputBytes != maxInputBytes) {
                value = value.Clone();
                value.MaxInputBytes = maxInputBytes;
            }
            _limits = value!;
        }
    }

    /// <summary>
    /// Maximum input size in bytes accepted before any parsing. Default: 512 MiB; <see cref="UntrustedDefaults"/> uses 64 MiB.
    /// A value set here also applies to limits assigned to <see cref="Limits"/> later.
    /// </summary>
    public long MaxInputBytes {
        get => _limits.MaxInputBytes;
        set {
            _maxInputBytes = value;
            if (_limits.MaxInputBytes != value) {
                PdfReadLimits limits = _limits.Clone();
                limits.MaxInputBytes = value;
                _limits = limits;
            }
        }
    }

    private PdfReadLimits _limits = new PdfReadLimits();
    private long? _maxInputBytes;

    /// <summary>
    /// Password used to open encrypted PDFs. The same value is tried as user and owner password for Standard security handler files.
    /// For Standard security revisions 5 and 6, passwords longer than 4096 UTF-16 characters are rejected before normalization.
    /// </summary>
    public string? Password { get; set; }

    /// <summary>
    /// Optional synchronous AES provider used to open Standard-security PDFs when platform AES-CBC is unavailable.
    /// </summary>
    public IOfficeAesCryptographyProvider? AesCryptographyProvider { get; set; }

    /// <summary>
    /// Recipient certificates and the security provider used to open PDFs encrypted with the public-key
    /// security handler (/Filter /Adobe.PubSec, /SubFilter adbe.pkcs7.s3, s4 or s5).
    /// </summary>
    public PdfPublicKeyDecryptionOptions? PublicKeyDecryption { get; set; }

    /// <summary>
    /// Controls whether authenticated user-password permission restrictions are enforced.
    /// Ignoring restrictions still requires the PDF to be successfully decrypted with a valid password.
    /// </summary>
    public PdfPermissionPolicy PermissionPolicy { get; set; } = PdfPermissionPolicy.Enforce;
    /// <summary>Prefer decoding via ToUnicode CMap when available. Default: true.</summary>
    public bool PreferToUnicode { get; set; } = true;
    /// <summary>Fallback to WinAnsi (Windows-1252) when no ToUnicode is present. Default: true.</summary>
    public bool UseWinAnsiFallback { get; set; } = true;
    /// <summary>Adjust X position using TJ kerning values (thousandths of font size). Default: true.</summary>
    public bool AdjustKerningFromTJ { get; set; } = true;
    /// <summary>
    /// Includes text inside PDF artifact marked-content sequences, such as page headers, footers,
    /// and chart decorations. Default: false, which returns logical document text.
    /// </summary>
    public bool IncludeArtifactText { get; set; }

    /// <summary>
    /// How a path or stream input is read. <see cref="PdfInputMode.Buffered"/> (the default) reads it into a buffer the
    /// document owns; <see cref="PdfInputMode.Seekable"/> reads it in place for large files and needs the input kept
    /// open and unchanged until the document is disposed. Byte array and memory inputs are always read in place.
    /// </summary>
    public PdfInputMode InputMode { get; set; } = PdfInputMode.Buffered;

    /// <summary>
    /// The length in bytes of a PDF embedded in a larger stream, read from the stream's current position. Only valid
    /// with <see cref="PdfInputMode.Seekable"/> and a stream input; <c>null</c> reads to the end of the stream.
    /// </summary>
    public long? InputLength { get; set; }

    /// <summary>
    /// The most pages that text extraction, the structured page extractors and logical reads with the built-in stages work on at the same time. <c>null</c> (the default) reads up to
    /// four pages at once, never more than the processor count; <c>1</c> reads every page on the calling thread, which
    /// suits callers that already process several documents in parallel. Documents with fewer than four pages are always
    /// read on the calling thread. The result is the same for every value.
    /// </summary>
    public int? MaxDegreeOfParallelism { get; set; }

    internal static PdfLoadOptions Resolve(PdfLoadOptions? options) {
        PdfLoadOptions effective = options ?? Default;
        Guard.NotNull(effective.Limits, nameof(Limits));
        effective.Limits.Validate();
        if (effective.Profile < PdfReadProfile.Fast || effective.Profile > PdfReadProfile.Structured)
            throw new ArgumentOutOfRangeException(nameof(options), effective.Profile, "Unknown PDF read profile.");
        Guard.NotNull(effective.LayoutOptions, nameof(LayoutOptions));
        if (effective.InputMode != PdfInputMode.Buffered && effective.InputMode != PdfInputMode.Seekable)
            throw new ArgumentOutOfRangeException(nameof(options), effective.InputMode, "Unknown PDF input mode.");
        if (effective.MaxDegreeOfParallelism is int degree && degree < 1)
            throw new ArgumentOutOfRangeException(nameof(options), degree, "PdfLoadOptions.MaxDegreeOfParallelism must be at least 1.");
        if (effective.InputLength.HasValue) {
            if (effective.InputMode != PdfInputMode.Seekable)
                throw new ArgumentException("PdfLoadOptions.InputLength requires PdfInputMode.Seekable.", nameof(options));
            if (effective.InputLength.Value <= 0)
                throw new ArgumentOutOfRangeException(nameof(options), effective.InputLength.Value, "The PDF input length must be greater than zero.");
        }
        return effective;
    }

    internal static PdfLoadOptions WithMinimumInputBytes(PdfLoadOptions? options, long minimumInputBytes) {
        PdfLoadOptions effective = Resolve(options);
        if (minimumInputBytes <= effective.Limits.MaxInputBytes) return effective;
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits.WithMinimumInputBytes(minimumInputBytes),
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    /// <summary>The same options with another permission policy, for internal checks that an already authorized operation needs.</summary>
    internal static PdfLoadOptions WithPermissionPolicy(PdfLoadOptions? options, PdfPermissionPolicy permissionPolicy) {
        PdfLoadOptions effective = Resolve(options);
        if (effective.PermissionPolicy == permissionPolicy) return effective;
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits,
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = permissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions WithGeneratedOutputGrowth(
        PdfLoadOptions? options,
        int minimumIndirectObjects,
        PdfGeneratedOutputGrowth growth) {
        PdfLoadOptions effective = Resolve(options);
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits.WithGeneratedOutput(effective.Limits.MaxInputBytes, minimumIndirectObjects, growth),
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions ForGeneratedOutput(
        PdfLoadOptions? sourceOptions,
        byte[] sourcePdf,
        byte[] outputPdf,
        PdfGeneratedOutputGrowth growth = default) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        PdfLoadOptions source = Resolve(sourceOptions);
        return ForGeneratedOutput(source, PdfSyntax.CountSourceStructuralMarkers(sourcePdf, source.Limits), outputPdf, growth);
    }

    /// <summary>
    /// Derives output read limits from source markers already measured under <paramref name="sourceOptions"/>. Only the
    /// source's header and startxref counts are read.
    /// </summary>
    internal static PdfLoadOptions ForGeneratedOutput(
        PdfLoadOptions? sourceOptions,
        PdfStructuralMarkerCounts sourceMarkers,
        byte[] outputPdf,
        PdfGeneratedOutputGrowth growth = default) {
        Guard.NotNull(outputPdf, nameof(outputPdf));
        PdfLoadOptions source = Resolve(sourceOptions);
        PdfStructuralMarkerCounts outputMarkers = PdfSyntax.InspectStructuralMarkers(outputPdf, source.Limits);
        int sourceHeaders = sourceMarkers.IndirectObjectHeaders;
        int outputHeaders = outputMarkers.IndirectObjectHeaders;
        int addedHeaders = Math.Max(0, outputHeaders - sourceHeaders);
        int reservedObjects = source.Limits.MaxIndirectObjects > int.MaxValue - addedHeaders
            ? int.MaxValue
            : source.Limits.MaxIndirectObjects + addedHeaders;
        int addedStartXrefMarkers = Math.Max(0, outputMarkers.StartXrefMarkers - sourceMarkers.StartXrefMarkers);
        PdfGeneratedOutputGrowth effectiveGrowth = new PdfGeneratedOutputGrowth(
            additionalRevisions: Math.Max(growth.AdditionalRevisions, addedStartXrefMarkers),
            additionalFormFields: growth.AdditionalFormFields,
            additionalAnnotationsPerPage: growth.AdditionalAnnotationsPerPage,
            minimumRawStreamBytes: Math.Max(growth.MinimumRawStreamBytes, outputMarkers.MaximumRawStreamBytes),
            minimumDecodedStreamBytes: Math.Max(growth.MinimumDecodedStreamBytes, outputMarkers.MaximumStructureStreamBytes),
            additionalTotalDecodedStreamBytes: growth.AdditionalTotalDecodedStreamBytes + outputMarkers.StructureStreamBytes,
            additionalPageContentBytes: growth.AdditionalPageContentBytes,
            additionalRetainedContentBytes: growth.AdditionalRetainedContentBytes,
            additionalDecodedTextCharacters: growth.AdditionalDecodedTextCharacters,
            minimumObjectCharacters: Math.Max(growth.MinimumObjectCharacters, outputMarkers.MaximumObjectCharacters),
            minimumTokensPerObject: Math.Max(growth.MinimumTokensPerObject, outputMarkers.MaximumObjectCharacters),
            minimumObjectNestingDepth: growth.MinimumObjectNestingDepth,
            additionalContentOperations: growth.AdditionalContentOperations,
            additionalContentOperands: growth.AdditionalContentOperands,
            additionalContentNestingDepth: growth.AdditionalContentNestingDepth,
            additionalPrintProductionContexts: Math.Max(growth.AdditionalPrintProductionContexts, addedHeaders),
            additionalPrintProductionOperations: growth.AdditionalPrintProductionOperations);

        return new PdfLoadOptions {
            ParsingMode = source.ParsingMode,
            Profile = source.Profile,
            IncludeImages = source.IncludeImages,
            IncludeFormWidgets = source.IncludeFormWidgets,
            RecoverDecodableTextForInspection = source.RecoverDecodableTextForInspection,
            PageSelector = source.PageSelector,
            LayoutOptions = CloneLayoutOptions(source.LayoutOptions),
            Pipeline = ClonePipelineOptions(source.Pipeline),
            Limits = source.Limits.WithGeneratedOutput(outputPdf.LongLength, Math.Max(outputMarkers.IndirectObjects, reservedObjects), effectiveGrowth),
            Password = source.Password,
            AesCryptographyProvider = source.AesCryptographyProvider,
            PublicKeyDecryption = source.PublicKeyDecryption,
            PermissionPolicy = source.PermissionPolicy,
            PreferToUnicode = source.PreferToUnicode,
            UseWinAnsiFallback = source.UseWinAnsiFallback,
            AdjustKerningFromTJ = source.AdjustKerningFromTJ,
            IncludeArtifactText = source.IncludeArtifactText,
            MaxDegreeOfParallelism = source.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions ForComposedOutput(
        PdfLoadOptions? primaryOptions,
        IEnumerable<PdfLoadOptions> sourceOptions,
        byte[] output,
        int minimumIndirectObjects,
        PdfFileForm form) {
        Guard.NotNull(output, nameof(output));
        Guard.NotNull(sourceOptions, nameof(sourceOptions));
        PdfLoadOptions primary = Resolve(primaryOptions);
        PdfLoadOptions[] sources = sourceOptions.Select(Resolve).ToArray();
        if (sources.Length == 0) {
            throw new ArgumentException("At least one source read-options instance is required for composed output.", nameof(sourceOptions));
        }

        PdfReadLimits limits = PdfReadLimits.ForComposedOutput(sources.Select(static source => source.Limits).ToArray(), output.LongLength, minimumIndirectObjects);
        if (form != PdfFileForm.ClassicTable) {
            PdfStructuralMarkerCounts written = PdfSyntax.InspectStructuralMarkers(output, limits);
            limits = limits.WithGeneratedOutput(output.LongLength, written.IndirectObjects, written.ToGrowth());
        }

        return new PdfLoadOptions {
            ParsingMode = primary.ParsingMode,
            Profile = primary.Profile,
            IncludeImages = primary.IncludeImages,
            IncludeFormWidgets = primary.IncludeFormWidgets,
            RecoverDecodableTextForInspection = primary.RecoverDecodableTextForInspection,
            PageSelector = primary.PageSelector,
            LayoutOptions = CloneLayoutOptions(primary.LayoutOptions),
            Pipeline = ClonePipelineOptions(primary.Pipeline),
            Limits = limits,
            PermissionPolicy = primary.PermissionPolicy,
            PreferToUnicode = primary.PreferToUnicode,
            UseWinAnsiFallback = primary.UseWinAnsiFallback,
            AdjustKerningFromTJ = primary.AdjustKerningFromTJ,
            IncludeArtifactText = primary.IncludeArtifactText,
            MaxDegreeOfParallelism = primary.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions WithMaximumContainerEntries(
        PdfLoadOptions? options,
        int maximumContainerEntries,
        long? maximumDecodedStreamBytes = null,
        long? maximumTotalDecodedStreamBytes = null,
        long? maximumTotalAttachmentBytes = null,
        bool preserveExistingDecodedStreamLimit = true,
        long? maximumRawStreamBytes = null,
        bool preserveExistingRawStreamLimit = true) {
        PdfLoadOptions effective = Resolve(options);
        if (maximumContainerEntries <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maximumContainerEntries), maximumContainerEntries, "Maximum container entries must be positive.");
        }
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits.WithMaximumContainerEntries(
                maximumContainerEntries,
                maximumDecodedStreamBytes,
                maximumTotalDecodedStreamBytes,
                maximumTotalAttachmentBytes,
                preserveExistingDecodedStreamLimit,
                maximumRawStreamBytes,
                preserveExistingRawStreamLimit),
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions WithPassword(PdfLoadOptions? options, string? password) {
        PdfLoadOptions effective = Resolve(options);
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits,
            Password = password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions WithPublicKeyDecryption(PdfLoadOptions? options, PdfPublicKeyDecryptionOptions? publicKeyDecryption) {
        PdfLoadOptions effective = Resolve(options);
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits,
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = publicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions WithAesCryptographyProvider(
        PdfLoadOptions? options,
        IOfficeAesCryptographyProvider? aesCryptographyProvider) {
        PdfLoadOptions effective = Resolve(options);
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits,
            Password = effective.Password,
            AesCryptographyProvider = aesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = effective.IncludeArtifactText,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }

    internal static PdfLoadOptions WithArtifactText(PdfLoadOptions? options) {
        PdfLoadOptions effective = Resolve(options);
        if (effective.IncludeArtifactText) return effective;
        return new PdfLoadOptions {
            ParsingMode = effective.ParsingMode,
            Profile = effective.Profile,
            IncludeImages = effective.IncludeImages,
            IncludeFormWidgets = effective.IncludeFormWidgets,
            RecoverDecodableTextForInspection = effective.RecoverDecodableTextForInspection,
            PageSelector = effective.PageSelector,
            LayoutOptions = CloneLayoutOptions(effective.LayoutOptions),
            Pipeline = ClonePipelineOptions(effective.Pipeline),
            Limits = effective.Limits,
            Password = effective.Password,
            AesCryptographyProvider = effective.AesCryptographyProvider,
            PublicKeyDecryption = effective.PublicKeyDecryption,
            PermissionPolicy = effective.PermissionPolicy,
            PreferToUnicode = effective.PreferToUnicode,
            UseWinAnsiFallback = effective.UseWinAnsiFallback,
            AdjustKerningFromTJ = effective.AdjustKerningFromTJ,
            IncludeArtifactText = true,
            MaxDegreeOfParallelism = effective.MaxDegreeOfParallelism
        };
    }
}
