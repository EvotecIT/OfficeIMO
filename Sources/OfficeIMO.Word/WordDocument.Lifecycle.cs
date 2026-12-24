using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IDisposable {

        /// <summary>Whether this document has released its package and owned resources.</summary>
        public bool IsDisposed => _disposed;

        /// <summary>Releases the document without the save that <see cref="OfficeDocumentPersistenceMode.SaveOnDispose"/> would make.</summary>
        internal void DiscardWithoutSaving() {
            _persistenceMode = OfficeDocumentPersistenceMode.Explicit;
            Dispose();
        }

        /// <summary>
        /// Releases resources associated with this <see cref="WordDocument"/> instance.
        /// </summary>
        public void Dispose() {
            if (this._disposed) {
                return;
            }

            Exception? persistenceFailure = null;
            if (_ownedModel != null && _persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose && !IsOwnedReadOnly) {
                try {
                    Save();
                } catch (Exception ex) {
                    persistenceFailure = ex;
                }
            }
            FinishDispose(persistenceFailure);
        }

        /// <summary>
        /// Releases resources associated with the document asynchronously.
        /// </summary>
        public async ValueTask DisposeAsync() {
            if (this._disposed) {
                return;
            }

            Exception? persistenceFailure = null;
            if (_ownedModel != null && _persistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose && !IsOwnedReadOnly) {
                try {
                    if (string.IsNullOrEmpty(FilePath) && OriginalStream != null) {
                        await SaveAsync(OriginalStream).ConfigureAwait(false);
                    } else {
                        await SaveAsync().ConfigureAwait(false);
                    }
                } catch (Exception ex) {
                    persistenceFailure = ex;
                }
            }
            FinishDispose(persistenceFailure);
        }

        /// <summary>
        /// Releases the package once the persistence policy has been applied, keeping a copy for paragraphs that are read
        /// after disposal. The caller's original stream stays open.
        /// </summary>
        private void FinishDispose(Exception? persistenceFailure) {
            var model = _ownedModel;
            if (model != null) {
                if (model.ParagraphsHandedOut) {
                    // Paragraphs read after disposal, as PowerShell output and using blocks do, read this copy.
                    try {
                        _disposedPackageBytes = model.CurrentBytes();
                        _disposedElementPositions = model.ElementPositions();
                        CaptureRunningStoryPositions();
                    } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or IOException or InvalidDataException or System.Xml.XmlException) {
                        // A document that can't be written keeps no copy; its paragraphs then fail as on a disposed document.
                        _disposedPackageBytes = null;
                    }
                    _disposedOpenSettings = _loadState?.PackageOptions;
                }
                model.Dispose();
                _simpleBodyText = null;
                _ownedModel = null;
                _packageView = null;
            }
            this._disposed = true;
            GC.SuppressFinalize(this);
            if (persistenceFailure != null) {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(persistenceFailure).Throw();
            }
        }

        internal void EnsureStyleDefinitionsInitialized() {
            if (FileOpenAccess == FileAccess.Read) return;
            GetStyleDefinitionsRoot(create: true);
        }

        internal WordSection _currentSection => this.Sections.Last();



    }
}
