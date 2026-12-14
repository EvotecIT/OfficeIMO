namespace OfficeIMO.PowerPoint {
    /// <summary>Controls PowerPoint save and conversion behavior.</summary>
    /// <remarks>
    /// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>: a save throws before it writes
    /// when the file type can't carry all of the presentation, such as macros in a PPTX file or newer effects in a PPT file.
    /// <see cref="OfficeLossPolicy.Report"/> writes it anyway and lists the loss in the returned <see cref="OfficeConversionReport"/>;
    /// <see cref="PowerPointDocument.AnalyzeLegacyPptWrite"/> lists what a binary PPT save would lose. <see cref="OfficeOutputOptions.FileConflict"/>
    /// applies to saves with a path and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written presentation.
    /// PowerPoint saves report no progress and format no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/>
    /// and <see cref="OfficeOutputOptions.Culture"/> must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointSaveOptions : OfficeOutputOptions {
        /// <summary>Creates save options that refuse loss.</summary>
        public PowerPointSaveOptions() {
            LossPolicy = OfficeLossPolicy.Fail;
        }

        /// <summary>Creates an independent copy, preserving which password and legacy encryption settings were explicitly assigned.</summary>
        public PowerPointSaveOptions Clone() => (PowerPointSaveOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = (PowerPointSaveOptions)MemberwiseClone();
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("PowerPoint");
            if (Progress != null) throw new ArgumentException("PowerPoint saves report no progress, so Progress must stay null.", nameof(Progress));
            if (!Enum.IsDefined(typeof(PowerPointFileFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
            if (!Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), SignatureMutationPolicy)) throw new ArgumentOutOfRangeException(nameof(SignatureMutationPolicy));
            if (_legacyKeySize < 40 || _legacyKeySize > 128 || _legacyKeySize % 8 != 0)
                throw new ArgumentOutOfRangeException(nameof(LegacyPptEncryptionKeySizeBits), "RC4 CryptoAPI keys must contain 40 through 128 bits in 8-bit increments.");
        }

        internal OfficeConversionLossPolicy ConversionLossPolicy {
            get => LossPolicy == OfficeLossPolicy.Report ? OfficeConversionLossPolicy.Allow : OfficeConversionLossPolicy.Block;
            set => LossPolicy = value == OfficeConversionLossPolicy.Allow ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        }
        private PowerPointFileFormat? _format;

        /// <summary>
        /// Physical output format for streams and byte encoding; a path selects it by extension. When not set, a macro-enabled
        /// presentation is written as PPTM and any other as PPTX.
        /// </summary>
        public PowerPointFileFormat Format { get => _format ?? PowerPointFileFormat.Pptx; set => _format = value; }
        internal PowerPointFileFormat? ExplicitFormat => _format;

        /// <summary>
        /// Gets or sets how saving handles digital signatures that rewriting the presentation would invalidate.
        /// The default blocks the save.
        /// </summary>
        public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; set; } = OfficeSignatureMutationPolicy.BlockSave;
        private string? _password;
        private bool _passwordSpecified;
        private int _legacyKeySize = 128;
        private bool _legacyEncryptProperties = true, _legacyAllowClearStreams;
        private bool _legacyKeySizeSpecified, _legacyPropertiesSpecified, _legacyClearStreamsSpecified;
        internal bool HasPasswordOverride => _passwordSpecified;
        internal bool HasLegacyEncryptionOverride => _legacyKeySizeSpecified || _legacyPropertiesSpecified || _legacyClearStreamsSpecified;
        internal int ResolveLegacyKeySize(int? source) => _legacyKeySizeSpecified ? _legacyKeySize : source ?? 128;
        internal bool ResolveLegacyProperties(bool? source) => _legacyPropertiesSpecified ? _legacyEncryptProperties : source ?? true;
        /// <summary>Output password. An unset value preserves loaded encryption; explicit null removes it.</summary>
        public string? Password { get => _password; set { _password = value; _passwordSpecified = true; } }
        internal string? ResolvePassword(string? loaded) => _passwordSpecified ? _password : loaded;

        /// <summary>
        /// Gets or sets the RC4 CryptoAPI key size used by encrypted PPT/POT/PPS saves.
        /// Valid values are 40 through 128 bits in 8-bit increments; the default is 128.
        /// </summary>
        public int LegacyPptEncryptionKeySizeBits { get => _legacyKeySize; set { _legacyKeySize = value; _legacyKeySizeSpecified = true; } }

        /// <summary>
        /// Gets or sets whether encrypted PPT/POT/PPS saves also encrypt the Office
        /// document-property streams. The default is <see langword="true"/>.
        /// </summary>
        public bool LegacyPptEncryptDocumentProperties { get => _legacyEncryptProperties; set { _legacyEncryptProperties = value; _legacyPropertiesSpecified = true; } }

        /// <summary>
        /// Gets or sets whether legacy encrypted saves may retain compound
        /// streams that the RC4 CryptoAPI format does not encrypt. The default
        /// is <see langword="false"/> so password-protected output cannot
        /// silently contain unknown clear-text payloads.
        /// </summary>
        public bool LegacyPptAllowUnencryptedCompoundStreams { get => _legacyAllowClearStreams; set { _legacyAllowClearStreams = value; _legacyClearStreamsSpecified = true; } }
    }
}
