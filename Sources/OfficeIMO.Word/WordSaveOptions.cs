namespace OfficeIMO.Word {
    /// <summary>
    /// Optional behaviors applied during Word document save operations.
    /// </summary>
    /// <remarks>
    /// <see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>: a save throws before it writes
    /// when the file type can't carry all of the document, such as macros in a DOCX file, exact colors, floating pictures,
    /// charts or formatting a DOC file has no place for, or legacy-only content of an imported DOC file. The refusal's report
    /// lists every such item. <see cref="OfficeLossPolicy.Report"/> writes the file anyway, approximating or leaving out
    /// that content, and lists each loss once in the returned <see cref="OfficeConversionReport"/>. A document setting a DOC file
    /// can't express, such as a compatibility option, leaves nothing to omit, so it refuses with
    /// <see cref="OfficeConversionException"/> under either policy. A DOC save still throws
    /// <see cref="NotSupportedException"/> when no DOC file can hold the document at all, such as a Word 6/95 source or more
    /// bookmarks than the format can number.
    /// <see cref="OfficeOutputOptions.FileConflict"/> applies to saves with a path and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
    /// limits the written document. Word saves report no progress and format no culture-dependent values, so
    /// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed class WordSaveOptions : OfficeOutputOptions {
        /// <summary>Creates save options that refuse loss.</summary>
        public WordSaveOptions() {
            LossPolicy = OfficeLossPolicy.Fail;
        }

        internal OfficeConversionLossPolicy ConversionLossPolicy {
            get => LossPolicy == OfficeLossPolicy.Report ? OfficeConversionLossPolicy.Allow : OfficeConversionLossPolicy.Block;
            set => LossPolicy = value == OfficeConversionLossPolicy.Allow ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        }

        internal bool AcceptsLoss => LossPolicy == OfficeLossPolicy.Report;

        /// <summary>Physical DOCX or DOC format for streams and byte output. Paths select their native format by extension.</summary>
        /// <remarks>A DOC save refuses content the format can't hold with <see cref="OfficeConversionException"/> under every
        /// <see cref="OfficeOutputOptions.LossPolicy"/>; it can't leave that content out yet.</remarks>
        public WordFileFormat Format { get; set; } = WordFileFormat.Docx;

        private string? _password;
        private bool _passwordSpecified;
        /// <summary>Output password. An explicitly assigned null removes encryption; an unset value preserves loaded encryption.</summary>
        public string? Password {
            get => _password;
            set { _password = value; _passwordSpecified = true; }
        }
        internal string? ResolvePassword(string? loadedPassword) => _passwordSpecified ? _password : loadedPassword;

        /// <summary>
        /// Gets or sets how saving handles digital signatures that rewriting the document would invalidate.
        /// The default blocks the save.
        /// </summary>
        public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; set; } = OfficeSignatureMutationPolicy.BlockSave;

        /// <summary>Creates an independent copy, preserving whether an output password was explicitly assigned.</summary>
        public WordSaveOptions Clone() => (WordSaveOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = new WordSaveOptions {
                Format = Format,
                SignatureMutationPolicy = SignatureMutationPolicy,
                _password = _password,
                _passwordSpecified = _passwordSpecified
            };
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Word");
            if (Progress != null) throw new ArgumentException("Word saves report no progress, so Progress must stay null.", nameof(Progress));
            if (Format is not (WordFileFormat.Docx or WordFileFormat.Doc))
                throw new ArgumentOutOfRangeException(nameof(Format), Format, "Word saves write Docx or Doc. Use ExportFlatOpc for Flat OPC XML.");
            if (!Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), SignatureMutationPolicy)) throw new ArgumentOutOfRangeException(nameof(SignatureMutationPolicy));
        }

        /// <summary>The validated copy one save works on.</summary>
        internal static WordSaveOptions CreateEffective(WordSaveOptions? options) {
            WordSaveOptions effective = options?.Clone() ?? new WordSaveOptions();
            effective.Validate();
            return effective;
        }

        internal WordSaveOptions WithLossPolicy(OfficeConversionLossPolicy lossPolicy) {
            WordSaveOptions copy = Clone();
            copy.ConversionLossPolicy = lossPolicy;
            return copy;
        }
    }

    /// <summary>
    /// Raised when a save operation is blocked because signature metadata is present.
    /// </summary>
    public sealed class WordSignatureSavePolicyException : InvalidOperationException {
        internal WordSignatureSavePolicyException(string operation, WordSignatureInfo signatureInfo)
            : base(CreateMessage(operation, signatureInfo)) {
            Operation = operation;
            SignatureInfo = signatureInfo;
        }

        /// <summary>
        /// Gets the save operation that was blocked.
        /// </summary>
        public string Operation { get; }

        /// <summary>
        /// Gets signature metadata discovered before the save was blocked.
        /// </summary>
        public WordSignatureInfo SignatureInfo { get; }

        private static string CreateMessage(string operation, WordSignatureInfo signatureInfo) {
            string count = signatureInfo.FindingCount.ToString(System.Globalization.CultureInfo.InvariantCulture);
            return operation + " was blocked because the document contains " + count
                + " digital-signature metadata item(s). Saving or rewriting a signed package may invalidate existing signatures. "
                + "Set WordSaveOptions.SignatureMutationPolicy to RemoveInvalidatedSignatures or PreserveSignatureMarkup explicitly to continue.";
        }
    }
}
