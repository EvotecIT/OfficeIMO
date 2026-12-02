using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.IO.Packaging;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        /// <summary>
        /// Path to the file backing this document.
        /// </summary>
        public string? FilePath { get; internal set; }

        /// <summary>
        /// Built-in (core) document properties (Title, Creator, etc.).
        /// </summary>
        public ExcelBuiltinDocumentProperties Properties { get; internal set; } = null!;

        /// <summary>
        /// Extended (application) properties (Company, Manager, etc.).
        /// </summary>
        public ExcelApplicationProperties ApplicationProperties { get; internal set; } = null!;

        /// <summary>
        /// Custom workbook properties keyed by property name.
        /// </summary>
        public ExcelCustomDocumentPropertyCollection CustomProperties { get; } = new ExcelCustomDocumentPropertyCollection();

        /// <summary>
        /// FileOpenAccess of the document
        /// </summary>
        public FileAccess FileOpenAccess => _deferredWorkbook != null
            ? (_deferredReadOnly ? FileAccess.Read : FileAccess.ReadWrite)
            : ExcelPartRef.Workbook(this).IsReadOnly ? FileAccess.Read : FileAccess.ReadWrite;

        /// <summary>Gets whether the workbook was loaded for reading or editing.</summary>
        public DocumentAccessMode AccessMode => FileOpenAccess == FileAccess.Read
            ? DocumentAccessMode.ReadOnly
            : DocumentAccessMode.ReadWrite;

        /// <summary>Gets the persistence policy selected when the workbook was created or loaded.</summary>
        public DocumentPersistenceMode PersistenceMode => _persistenceMode;

        /// <summary>
        /// Indicates whether <see cref="ValidateDocument"/> returns neither findings nor incomplete-coverage diagnostics.
        /// </summary>
        public bool DocumentIsValid {
            get {
                if (DocumentValidationErrors.Count > 0) {
                    return false;
                }

                return true;
            }
        }

        /// <summary>
        /// Gets the findings from <see cref="ValidateDocument"/>.
        /// </summary>
        public List<OfficeOpenXmlValidationError> DocumentValidationErrors {
            get {
                return ValidateDocument();
            }
        }
    }
}
