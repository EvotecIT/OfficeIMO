using System.Net.Http;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Controls HTTP workbook loading behavior for <see cref="ExcelDocument"/> and its public reader APIs.
    /// </summary>
    public sealed partial class ExcelLoadOptions {
        /// <summary>
        /// Gets or sets the allowed URI schemes. Defaults to HTTPS only.
        /// </summary>
        public ExcelUriSchemePolicy SchemePolicy { get; set; } = ExcelUriSchemePolicy.HttpsOnly;

        /// <summary>
        /// Gets or sets the network settings for <see cref="ExcelDocument.LoadAsync(Uri, ExcelLoadOptions?, CancellationToken)"/>
        /// and the URI reader APIs: response size and time limits, redirects, host and content-type allowlists, headers and
        /// user agent. Defaults: 100 MiB, 100 seconds, 10 redirects, user agent <c>OfficeIMO.Excel</c>, public hosts only.
        /// </summary>
        /// <remarks>URI load and read APIs apply <see cref="OfficeRemoteLoadOptions.MaxResponseBytes"/> alongside
        /// <see cref="MaxInputBytes"/> and the package-security limits. A byte failure reports OfficeLimitExceededException with
        /// owner excel and the binding property name (MaxResponseBytes or MaxInputBytes). A binding
        /// PackageSecurity.MaxPackageBytes policy keeps OfficePackageSecurityException with its PackageSize rule. When
        /// <see cref="OfficeRemoteLoadOptions.AllowedContentTypes"/> is not empty, a response that declares another media type
        /// is refused.</remarks>
        public OfficeRemoteLoadOptions Remote {
            get => _remote ??= CreateDefaultRemote();
            set => _remote = value ?? throw new ArgumentNullException(nameof(value));
        }

        private OfficeRemoteLoadOptions? _remote;

        internal static OfficeRemoteLoadOptions CreateDefaultRemote() => new OfficeRemoteLoadOptions {
            MaxResponseBytes = 100L * 1024L * 1024L,
            Timeout = TimeSpan.FromSeconds(100),
            MaxRedirects = 10,
            UserAgent = "OfficeIMO.Excel"
        };

        /// <summary>
        /// Gets or sets whether a download must begin with a ZIP, compound Excel, or supported raw BIFF workbook header.
        /// </summary>
        public bool ValidateZipHeader { get; set; } = true;

        /// <summary>
        /// Gets or sets an optional progress sink invoked as response bytes are copied.
        /// </summary>
        public IProgress<ExcelHttpLoadProgress>? Progress { get; set; }

        internal HttpMessageHandler? HttpMessageHandler { get; set; }
    }

    /// <summary>
    /// Defines which URI schemes are allowed for remote workbook loads.
    /// </summary>
    public enum ExcelUriSchemePolicy {
        /// <summary>
        /// Only HTTPS workbook URIs are allowed.
        /// </summary>
        HttpsOnly,

        /// <summary>
        /// HTTP and HTTPS workbook URIs are allowed.
        /// </summary>
        HttpAndHttps
    }

    /// <summary>
    /// Progress information emitted while a remote workbook is downloaded.
    /// </summary>
    public readonly struct ExcelHttpLoadProgress {
        /// <summary>
        /// Initializes a new instance of the <see cref="ExcelHttpLoadProgress"/> struct.
        /// </summary>
        public ExcelHttpLoadProgress(long bytesRead, long? contentLength) {
            BytesRead = bytesRead;
            ContentLength = contentLength;
        }

        /// <summary>
        /// Gets the number of bytes downloaded so far.
        /// </summary>
        public long BytesRead { get; }

        /// <summary>
        /// Gets the response content length when the server provided one.
        /// </summary>
        public long? ContentLength { get; }
    }
}
