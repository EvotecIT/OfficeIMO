using OfficeIMO.Core.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents a PowerPoint presentation providing create, load, and save operations.
    /// </summary>
    public sealed partial class PowerPointDocument : IOfficeDocument, IAsyncDisposable {
        OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.PowerPoint;

        private OfficeDocumentAccessMode _accessMode;
        private OfficeDocumentProperties? _properties;
        private PowerPointCorePropertyStore? _corePropertyStore;
        private PowerPointApplicationProperties? _applicationProperties;
        private long _slideRelationshipSearchStart = 1;
        private string _filePath;
        private Stream? _packageStream;
        private Stream? _sourceStream;
        private OfficeDocumentPersistenceMode _persistenceMode = OfficeDocumentPersistenceMode.Explicit;
        private long _maximumSlideXmlCharacters = PowerPointXmlReader.MaximumPackageXmlCharacters;
        private bool _discardChangesOnDispose;
        private PowerPointSlideSize? _slideSize;
        private bool _disposed = false;
        private const int StreamBufferSize = 4096;
        private const string DefaultSectionName = "Section 1";
        private const string TableStylesResourceName = "OfficeIMO.PowerPoint.Resources.tableStyles.xml";
        private PowerPointPackageType? _loadedDocumentType;

        private PowerPointDocument(string filePath, OfficeDocumentAccessMode accessMode) {
            _filePath = filePath;
            _accessMode = accessMode;
            _loadedDocumentType = PowerPointPackageType.Presentation;
        }

        private bool IsLoadedStandardPresentation => _loadedDocumentType == PowerPointPackageType.Presentation;

        /// <summary>The format of an Open XML source as its document type gives it, or null when it is not known.</summary>
        private OfficeFormatDescriptor? OpenXmlFormatDescriptor =>
            _loadedDocumentType is { } documentType ? PowerPointFormatCatalog.GetDescriptor(documentType) : null;

        /// <summary>Whether an Open XML source is a macro-enabled presentation.</summary>
        private bool IsMacroEnabledOpenXmlSource => _loadedDocumentType == PowerPointPackageType.MacroEnabledPresentation;

        /// <summary>Whether the shared chart axis seed already covers this package's charts.</summary>
        internal bool ChartAxisSeedApplied { get; set; }

        private static byte[] ReadAllBytes(Stream stream) {
            return OfficeStreamReader.ReadAllBytes(stream);
        }

        /// <summary>Gets the destination path associated with the presentation, if any.</summary>
        public string? FilePath => string.IsNullOrEmpty(_filePath) ? null : _filePath;

        /// <summary>Gets the configured persistence behavior.</summary>
        public OfficeDocumentPersistenceMode PersistenceMode => _persistenceMode;

        /// <summary>Gets whether the presentation is editable or read-only.</summary>
        public OfficeDocumentAccessMode AccessMode {
            get {
                ThrowIfDisposed();
                return _accessMode;
            }
        }

        /// <summary>
        ///     Collection of slides in the presentation.
        /// </summary>
        public IReadOnlyList<PowerPointSlide> Slides {
            get {
                ThrowIfDisposed();
                // Until a slide is needed, the count comes from the slide list the load read.
                return _slideView ??= new DeferredSlideList(this);
            }
        }

        private DeferredSlideList? _slideView;

        /// <summary>The slides of the presentation, read lazily from its package.</summary>
        private sealed class DeferredSlideList(PowerPointDocument owner) : IReadOnlyList<PowerPointSlide> {
            public int Count {
                get {
                    owner.ThrowIfDisposed();
                    return owner._deferredSlideCount;
                }
            }

            public PowerPointSlide this[int index] {
                get {
                    owner.ThrowIfDisposed();
                    return ReadSlides()[index];
                }
            }

            public IEnumerator<PowerPointSlide> GetEnumerator() {
                owner.ThrowIfDisposed();
                // A copy, so the slides read while enumerating may change the list.
                return ReadSlides().ToList().GetEnumerator();
            }

            private List<PowerPointSlide> ReadSlides() =>
                owner.GetPackageSlides() ?? throw new InvalidDataException("The presentation has an invalid slide list.");

            System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
        }

        /// <summary>
        ///     Gets the core document properties: title, author, dates and the other built-in values.
        /// </summary>
        public OfficeDocumentProperties Properties => _properties ??= new OfficeDocumentProperties(CorePropertyStore);

        internal PowerPointCorePropertyStore CorePropertyStore => _corePropertyStore ??= new PowerPointCorePropertyStore(this);

        /// <summary>
        ///     Extended application properties for the presentation.
        /// </summary>
        public PowerPointApplicationProperties ApplicationProperties => _applicationProperties ??= new PowerPointApplicationProperties(this);

        /// <summary>
        ///     Slide size information for the presentation.
        /// </summary>
        public PowerPointSlideSize SlideSize {
            get {
                ThrowIfDisposed();
                return _slideSize ??= new PowerPointSlideSize(this);
            }
        }

        /// <summary>
        ///     Replaces text on every slide; options can select regular-expression matching.
        /// </summary>
        /// <param name="text">Text to find.</param>
        /// <param name="replacement">Replacement text; <c>null</c> removes each match.</param>
        /// <param name="options">Comparison settings. Use <see cref="PowerPointTextSearchOptions"/> to change the table and notes scope. <c>null</c> matches ordinally, ignoring case, inside or across words, in textboxes and tables but not notes.</param>
        /// <returns>The number of replaced matches.</returns>
        /// <remarks>Matches in textboxes and tables can span adjacent runs within one paragraph. See <see cref="PowerPointSlide.ReplaceAll"/> for scope and formatting.</remarks>
        public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
            ThrowIfDisposed();
            OfficeTextSearch.ValidateSearchText(text, nameof(text));

            // The package fast path matches literal text only.
            int count = 0;
            if (!OfficeTextSearch.IsRegularExpression(options) && TryReplaceAllInPackage(text, replacement, options, out count)) return count;
            foreach (PowerPointSlide slide in Slides) {
                count += slide.ReplaceAll(text, replacement, options);
            }
            return count;
        }

        private void ThrowIfDisposed() {
            if (_disposed) {
                throw new ObjectDisposedException(nameof(PowerPointDocument));
            }
        }
    }
}
