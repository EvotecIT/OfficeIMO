using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio.Stencils {
    /// <summary>
    /// Embedded preview/icon image payload extracted from a package-backed stencil master.
    /// </summary>
    public sealed class VisioStencilPreviewImageData {
        private readonly byte[] _data;

        internal VisioStencilPreviewImageData(string masterId, string masterNameU, string? masterName, VisioStencilPreviewImage previewImage, byte[] data) {
            ArgumentException.ThrowIfNullOrWhiteSpace(masterId);
            ArgumentException.ThrowIfNullOrWhiteSpace(masterNameU);
            ArgumentNullException.ThrowIfNull(previewImage);
            ArgumentNullException.ThrowIfNull(data);
            if (data.Length == 0) throw new ArgumentException("Preview image payload cannot be empty.", nameof(data));

            MasterId = masterId;
            MasterNameU = masterNameU;
            MasterName = string.IsNullOrWhiteSpace(masterName) ? null : masterName;
            PreviewImage = previewImage;
            _data = data.ToArray();
        }

        /// <summary>Source master identifier.</summary>
        public string MasterId { get; }

        /// <summary>Source master universal name.</summary>
        public string MasterNameU { get; }

        /// <summary>Source master display name, when present.</summary>
        public string? MasterName { get; }

        /// <summary>Preview image metadata associated with the extracted payload.</summary>
        public VisioStencilPreviewImage PreviewImage { get; }

        /// <summary>Embedded preview image length in bytes.</summary>
        public long Length => _data.Length;

        /// <summary>Returns a copy of the embedded preview image bytes.</summary>
        public byte[] ToBytes() => _data.ToArray();

        /// <summary>Stable file name suitable for saving the extracted preview payload.</summary>
        public string SuggestedFileName {
            get {
                string extension = string.IsNullOrWhiteSpace(PreviewImage.Extension)
                    ? ".bin"
                    : PreviewImage.Extension!.StartsWith(".", StringComparison.Ordinal) ? PreviewImage.Extension! : "." + PreviewImage.Extension;
                return Sanitize(MasterId + "-" + MasterNameU) + extension;
            }
        }

        /// <summary>Saves the preview payload to a file and returns the save report.</summary>
        /// <param name="path">Destination path.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        public OfficeConversionReport Save(string path, VisioStencilPreviewSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            options = VisioStencilPreviewSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToPath(ReportFormat, path, options, 1, _ => _data, cancellationToken);
        }

        /// <summary>Writes the preview payload to a caller-owned stream, which stays open, and returns the save report.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        public OfficeConversionReport Save(Stream stream, VisioStencilPreviewSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(stream);
            options = VisioStencilPreviewSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToStream(ReportFormat, stream, options, 1, _ => _data, cancellationToken);
        }

        /// <summary>Saves the preview payload to a file asynchronously and returns the save report.</summary>
        /// <param name="path">Destination path.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        public Task<OfficeConversionReport> SaveAsync(string path, VisioStencilPreviewSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            options = VisioStencilPreviewSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToPathAsync(ReportFormat, path, options, 1, _ => _data, cancellationToken);
        }

        /// <summary>Writes the preview payload to a caller-owned stream asynchronously; the stream stays open.</summary>
        /// <param name="stream">Writable destination stream.</param>
        /// <param name="options">Save settings, or null for the defaults.</param>
        /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
        public Task<OfficeConversionReport> SaveAsync(Stream stream, VisioStencilPreviewSaveOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(stream);
            options = VisioStencilPreviewSaveOptions.Snapshot(options);
            return OfficeOutputBytes.SaveToStreamAsync(ReportFormat, stream, options, 1, _ => _data, cancellationToken);
        }

        private const string ReportFormat = "VisioStencilPreviewImage";

        private static string Sanitize(string value) {
            char[] invalid = Path.GetInvalidFileNameChars();
            char[] chars = value
                .Select(ch => invalid.Contains(ch) || char.IsWhiteSpace(ch) ? '-' : ch)
                .ToArray();
            string sanitized = new string(chars).Trim('-');
            return string.IsNullOrWhiteSpace(sanitized) ? "preview" : sanitized;
        }
    }
}
