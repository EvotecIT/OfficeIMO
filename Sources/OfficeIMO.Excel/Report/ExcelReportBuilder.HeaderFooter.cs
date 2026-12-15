using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelReportBuilder {
        /// <summary>
        /// Asynchronously sets a header logo from a URL and optional header text.
        /// </summary>
        public async Task<ExcelReportBuilder> HeaderLogoFromUrlAsync(string url, ExcelHeaderFooterPosition position = ExcelHeaderFooterPosition.Right,
                                           OfficeLength? width = null, OfficeLength? height = null,
                                           string? leftText = null, string? centerText = null, string? rightText = null,
                                           CancellationToken cancellationToken = default) {
            if (width.HasValue && width.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(width));
            if (height.HasValue && height.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(height));
            OfficeRemoteImage remote = await OfficeRemoteImageLoader.LoadAsync(
                url,
                cancellationToken: cancellationToken).ConfigureAwait(false);
            Sheet.SetHeaderCore(leftText, centerText, rightText);
            Sheet.SetHeaderImageCore(position, remote.ToBytes(), remote.ContentType, width, height);
            return this;
        }

        /// <summary>Sets a header logo using an explicit remote-network policy.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public async Task<ExcelReportBuilder> HeaderLogoFromUrlAsync(string url, OfficeRemoteImageLoadOptions remoteImageOptions,
#pragma warning restore RS0026
                                           ExcelHeaderFooterPosition position = ExcelHeaderFooterPosition.Right,
                                           OfficeLength? width = null, OfficeLength? height = null,
                                           string? leftText = null, string? centerText = null, string? rightText = null,
                                           CancellationToken cancellationToken = default) {
            if (width.HasValue && width.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(width));
            if (height.HasValue && height.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(height));
            ArgumentNullException.ThrowIfNull(remoteImageOptions);
            OfficeRemoteImage remote = await OfficeRemoteImageLoader.LoadAsync(url, remoteImageOptions, cancellationToken).ConfigureAwait(false);
            Sheet.SetHeaderCore(leftText, centerText, rightText);
            Sheet.SetHeaderImageCore(position, remote.ToBytes(), remote.ContentType, width, height);
            return this;
        }

        /// <summary>
        /// Asynchronously sets a footer logo from a URL and optional footer text.
        /// </summary>
        public async Task<ExcelReportBuilder> FooterLogoFromUrlAsync(string url, ExcelHeaderFooterPosition position = ExcelHeaderFooterPosition.Right,
                                           OfficeLength? width = null, OfficeLength? height = null,
                                           string? leftText = null, string? centerText = null, string? rightText = null,
                                           CancellationToken cancellationToken = default) {
            if (width.HasValue && width.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(width));
            if (height.HasValue && height.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(height));
            OfficeRemoteImage remote = await OfficeRemoteImageLoader.LoadAsync(
                url,
                cancellationToken: cancellationToken).ConfigureAwait(false);
            Sheet.SetFooterCore(leftText, centerText, rightText);
            Sheet.SetFooterImageCore(position, remote.ToBytes(), remote.ContentType, width, height);
            return this;
        }

        /// <summary>Sets a footer logo using an explicit remote-network policy.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
        public async Task<ExcelReportBuilder> FooterLogoFromUrlAsync(string url, OfficeRemoteImageLoadOptions remoteImageOptions,
#pragma warning restore RS0026
                                           ExcelHeaderFooterPosition position = ExcelHeaderFooterPosition.Right,
                                           OfficeLength? width = null, OfficeLength? height = null,
                                           string? leftText = null, string? centerText = null, string? rightText = null,
                                           CancellationToken cancellationToken = default) {
            if (width.HasValue && width.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(width));
            if (height.HasValue && height.Value <= OfficeLength.Zero) throw new System.ArgumentOutOfRangeException(nameof(height));
            ArgumentNullException.ThrowIfNull(remoteImageOptions);
            OfficeRemoteImage remote = await OfficeRemoteImageLoader.LoadAsync(url, remoteImageOptions, cancellationToken).ConfigureAwait(false);
            Sheet.SetFooterCore(leftText, centerText, rightText);
            Sheet.SetFooterImageCore(position, remote.ToBytes(), remote.ContentType, width, height);
            return this;
        }
    }
}
