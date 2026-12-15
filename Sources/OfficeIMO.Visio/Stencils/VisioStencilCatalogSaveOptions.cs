namespace OfficeIMO.Visio.Stencils {
    /// <summary>Controls how a stencil catalog manifest is saved.</summary>
    /// <remarks>
    /// The manifest carries every catalog value, so <see cref="OfficeOutputOptions.LossPolicy"/> has nothing to refuse.
    /// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/>
    /// limits the manifest. Catalog saves report no progress and write invariant values, so
    /// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
    /// </remarks>
    public sealed class VisioStencilCatalogSaveOptions : OfficeOutputOptions {
        /// <summary>Creates save options that refuse loss.</summary>
        public VisioStencilCatalogSaveOptions() {
            LossPolicy = OfficeLossPolicy.Fail;
        }

        /// <summary>Creates an independent copy.</summary>
        public VisioStencilCatalogSaveOptions Clone() => (VisioStencilCatalogSaveOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = (VisioStencilCatalogSaveOptions)MemberwiseClone();
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Visio stencil catalog");
            if (Progress != null) throw new ArgumentException("Stencil catalog saves report no progress, so Progress must stay null.", nameof(Progress));
        }

        internal static VisioStencilCatalogSaveOptions Snapshot(VisioStencilCatalogSaveOptions? options) {
            VisioStencilCatalogSaveOptions copy = options?.Clone() ?? new VisioStencilCatalogSaveOptions();
            copy.Validate();
            return copy;
        }
    }
}
