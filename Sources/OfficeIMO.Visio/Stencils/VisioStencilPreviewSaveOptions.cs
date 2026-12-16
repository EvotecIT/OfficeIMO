namespace OfficeIMO.Visio.Stencils {
    /// <summary>
    /// Settings for saving an extracted stencil preview image. The payload is written as stored in the package, so nothing is lost;
    /// <see cref="OfficeOutputOptions.FileConflict"/> decides what a path save does with an existing file.
    /// </summary>
    public sealed class VisioStencilPreviewSaveOptions : OfficeOutputOptions {
        /// <summary>Creates an independent copy.</summary>
        public VisioStencilPreviewSaveOptions Clone() => (VisioStencilPreviewSaveOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            var copy = (VisioStencilPreviewSaveOptions)MemberwiseClone();
            CopyOutputOptionsTo(copy);
            return copy;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            RejectCulture("Visio stencil preview image");
            if (Progress != null) throw new ArgumentException("Stencil preview saves report no progress, so Progress must stay null.", nameof(Progress));
        }

        internal static VisioStencilPreviewSaveOptions Snapshot(VisioStencilPreviewSaveOptions? options) {
            VisioStencilPreviewSaveOptions copy = options?.Clone() ?? new VisioStencilPreviewSaveOptions();
            copy.Validate();
            return copy;
        }
    }
}
