using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.LegacyPpt;

namespace OfficeIMO.PowerPoint {
    /// <summary>Controls creation and persistence of a PowerPoint presentation.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointCreateOptions : OfficeCreateOptions {
        /// <summary>
        /// Optional `.pptx` or `.potx` template copied into a new presentation with its masters, layouts, theme, and assets.
        /// <see cref="TemplateSlides"/> selects which of its slides are kept.
        /// </summary>
        public string? Template { get; set; }

        /// <summary>Which slides of <see cref="Template"/> are kept. Default: all of them.</summary>
        public PowerPointTemplateSlideRetention TemplateSlides { get; set; } = PowerPointTemplateSlideRetention.All;

        /// <summary>Zero-based template slide indexes kept when <see cref="TemplateSlides"/> is Selected.</summary>
        public ISet<int> TemplateSlideIndexes { get; } = new HashSet<int>();

        /// <summary>Marks the kept template slides hidden, useful for reference or appendix slides.</summary>
        public bool HideTemplateSlides { get; set; }

        /// <summary>Theme for a new deck. Null uses OfficeTheme.Default; a template keeps its styling unless a theme is explicitly supplied.</summary>
        public OfficeTheme? Theme { get; set; }

    }

    /// <summary>Controls access, persistence, and package behavior when loading a PowerPoint presentation.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointLoadOptions : OfficeLoadOptions {
        /// <summary>Returns an independent copy, so one call can change it without changing the options another call uses.</summary>
        public PowerPointLoadOptions Clone() => Snapshot();

        internal PowerPointLoadOptions Snapshot() {
            var copy = (PowerPointLoadOptions)MemberwiseClone();
            copy.PackageSecurity = PackageSecurity?.Snapshot();
            copy.PackageOptions = PackageOptions?.Snapshot();
            copy._legacyOptions = _legacyOptions?.Snapshot();
            return copy;
        }

        /// <summary>
        /// Package resource limits and active-content policy. Null accepts any content and refuses only a package that unpacks to
        /// more than 1 GiB and more than 200 times its size.
        /// </summary>
        public OfficePackageSecurityOptions? PackageSecurity { get; set; }

        /// <summary>
        /// What happens when the editable model cannot carry all of the source. <see cref="OfficeLossPolicy.Report"/>, the
        /// default, loads the presentation and lists the loss in the load report; <see cref="OfficeLossPolicy.Fail"/> refuses it.
        /// </summary>
        public OfficeLossPolicy LossPolicy { get; set; }

        /// <summary>Captures same-source structural package observations during the load without executing content.</summary>
        public bool CaptureSourcePackageSecurity { get; set; }

        /// <summary>Default maximum complete source size (512 MiB).</summary>
        public static long DefaultMaxInputBytes => 512L * 1024L * 1024L;

        /// <summary>Creates bounded options that reject active, embedded, and externally linked package content.</summary>
        public static PowerPointLoadOptions UntrustedDefaults => new PowerPointLoadOptions {
            PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults,
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 16L * 1024 * 1024 },
            MaxLegacyInputBytes = 64 * 1024 * 1024,
            MaxDecodedStorageBytes = 64L * 1024 * 1024,
            MaxRecordCount = 1_000_000
        };

        /// <summary>
        /// Maximum presentation bytes buffered by load APIs. Default: 512 MiB. Use <see cref="long.MaxValue"/> for no limit.
        /// </summary>
        public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>Allows native binary PPT projection into an Open XML model. Default: true. False rejects that source family before secondary payload projection, including mislabeled input.</summary>
        public bool AllowLegacyProjection { get; set; } = true;

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }

        /// <summary>Provides optional limits and diagnostics settings for binary PPT/POT/PPS sources.</summary>
        internal LegacyPptImportOptions? LegacyPptImportOptions { get => _legacyOptions ?? CreateLegacyOptions(); set => _legacyOptions = value; }
        /// <summary>Gets or sets whether recognized but unsupported content is reported as warnings.</summary>
        public bool ReportUnsupportedContent { get; set; } = true;
        /// <summary>Gets or sets the maximum number of binary records traversed. Default: 8,000,000.</summary>
        public int MaxRecordCount { get; set; } = 8_000_000;
        /// <summary>Gets or sets the maximum number of decoded slides.</summary>
        public int MaxSlideCount { get; set; } = 10_000;
        /// <summary>Gets or sets the maximum nested record depth.</summary>
        public int MaxRecordDepth { get; set; } = 64;
        /// <summary>Gets or sets the maximum number of decoded main and title masters.</summary>
        public int MaxMasterCount { get; set; } = 4096;
        /// <summary>Gets or sets the maximum aggregate number of decoded connector rules.</summary>
        public int MaxConnectorRuleCount { get; set; } = 100_000;
        /// <summary>Gets or sets the maximum aggregate number of decoded comments.</summary>
        public int MaxCommentCount { get; set; } = 100_000;
        /// <summary>Gets or sets the maximum number of PPT9 style entries decoded for one text body.</summary>
        public int MaxTextStyle9EntryCount { get; set; } = 100_000;
        /// <summary>Maximum aggregate decoded storage bytes in a legacy presentation. Default: 512 MiB.</summary>
        public long MaxDecodedStorageBytes { get; set; } = LegacyPptImportOptions.DefaultMaxInputBytes;
        private LegacyPptImportOptions CreateLegacyOptions() => new LegacyPptImportOptions {
            MaxInputBytes = (int)Math.Min(MaxInputBytes, MaxLegacyInputBytes),
            Password = Password,
            ReportUnsupportedContent = ReportUnsupportedContent,
            MaxRecordCount = MaxRecordCount,
            MaxSlideCount = MaxSlideCount,
            MaxRecordDepth = MaxRecordDepth,
            MaxMasterCount = MaxMasterCount,
            MaxConnectorRuleCount = MaxConnectorRuleCount,
            MaxCommentCount = MaxCommentCount,
            MaxTextStyle9EntryCount = MaxTextStyle9EntryCount,
            MaxDecodedStorageBytes = MaxDecodedStorageBytes,
        };
        private LegacyPptImportOptions? _legacyOptions;
        /// <summary>Password used to open an encrypted source.</summary>
        public string? Password { get; set; }
        /// <summary>Maximum binary source bytes. Default: 512 MiB.</summary>
        public int MaxLegacyInputBytes { get; set; } = LegacyPptImportOptions.DefaultMaxInputBytes;

    }
}
