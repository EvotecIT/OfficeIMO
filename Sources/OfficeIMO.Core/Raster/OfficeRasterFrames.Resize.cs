namespace OfficeIMO.Drawing {
    public sealed partial class OfficeRasterFrames {
        /// <summary>Returns every frame resized as <see cref="OfficeRasterImage.Resize"/> does, keeping timing and playback count.</summary>
        /// <remarks>Source, result and the largest temporary storage are checked before any frame is resized.
        /// A planning failure or cancellation leaves this sequence unchanged.</remarks>
        /// <param name="width">Target width in pixels, or zero to follow the height.</param>
        /// <param name="height">Target height in pixels, or zero to follow the width.</param>
        /// <param name="options">Fit, sampling filter and filtering color space.</param>
        /// <param name="cancellationToken">Cancels planning and filtering.</param>
        public OfficeRasterFrames Resize(int width, int height, OfficeRasterResizeOptions? options = null, CancellationToken cancellationToken = default) =>
            Resize(width, height, options, additionalRetainedBytes: 0L, cancellationToken);

        internal OfficeRasterFrames Resize(int width, int height, OfficeRasterResizeOptions? options, long additionalRetainedBytes,
            CancellationToken cancellationToken) {
            return ResizeFrames(source => OfficeRasterResampler.PlanResize(source.Width, source.Height,
                    OfficeRasterResizeOptions.ForSize(source.Width, source.Height, width, height, options), cancellationToken),
                cancellationToken, additionalRetainedBytes);
        }

        /// <summary>Returns every frame scaled by a percentage with bicubic sampling, keeping timing and playback count.</summary>
        /// <remarks>Each dimension is multiplied by the percentage, rounded down and kept at least one pixel, so frames of different
        /// sizes keep their proportions. Storage is checked before any frame is scaled.</remarks>
        /// <param name="percentage">Positive scale, where 100 keeps the size.</param>
        /// <param name="cancellationToken">Cancels planning and filtering.</param>
        public OfficeRasterFrames Scale(int percentage, CancellationToken cancellationToken = default) =>
            Scale(percentage, additionalRetainedBytes: 0L, cancellationToken);

        internal OfficeRasterFrames Scale(int percentage, long additionalRetainedBytes, CancellationToken cancellationToken) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(percentage);
            return ResizeFrames(source => {
                long width = Math.Max(1L, (long)source.Width * percentage / 100L);
                long height = Math.Max(1L, (long)source.Height * percentage / 100L);
                if (width > int.MaxValue || height > int.MaxValue) {
                    throw new ArgumentOutOfRangeException(nameof(percentage), "Scaled dimensions are not representable.");
                }
                return OfficeRasterResampler.PlanResize(source.Width, source.Height, new OfficeRasterResizeOptions {
                    Width = (int)width, Height = (int)height, Fit = OfficeImageFit.Stretch
                }, cancellationToken);
            }, cancellationToken, additionalRetainedBytes);
        }

        private OfficeRasterFrames ResizeFrames(Func<OfficeRasterImage, OfficeRasterResizePlan> createPlan,
            CancellationToken cancellationToken, long additionalRetainedBytes) {
            ArgumentOutOfRangeException.ThrowIfNegative(additionalRetainedBytes);
            if (additionalRetainedBytes > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentException("Additional retained storage exceeds the managed image limit.", nameof(additionalRetainedBytes));
            cancellationToken.ThrowIfCancellationRequested();
            var plans = new OfficeRasterResizePlan[Count];
            long temporaryBytes = 0;
            for (int i = 0; i < Count; i++) {
                OfficeRasterImage source = this[i].Image;
                plans[i] = createPlan(source);
                temporaryBytes = Math.Max(temporaryBytes, plans[i].AdditionalWorkingBytes);
            }
            int planningIndex = 0, mappingIndex = 0;
            return Transform(source => source.WithMetadata(OfficeRasterResampler.Resize(source, plans[mappingIndex++], cancellationToken)),
                _ => { OfficeRasterResizePlan plan = plans[planningIndex++]; return (plan.Width, plan.Height); },
                checked(additionalRetainedBytes + temporaryBytes + Count * 128L), cancellationToken);
        }
    }
}
