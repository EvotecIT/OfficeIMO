using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IOfficeDocument, IAsyncDisposable {
        OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Excel;


        /// <summary>
        /// Path to the file backing this document.
        /// </summary>
        public string? FilePath { get; internal set; }

        /// <summary>The file of another format this unsaved workbook was converted from, which headers and footers name.</summary>
        internal string? SourceFilePath { get; set; }

        /// <summary>The path that file name fields in headers and footers show.</summary>
        internal string? HeaderFooterFilePath => string.IsNullOrWhiteSpace(FilePath) ? SourceFilePath : FilePath;

        /// <summary>
        /// Gets the core document properties: title, author, dates and the other built-in values.
        /// </summary>
        public OfficeDocumentProperties Properties { get; private set; } = null!;

        /// <summary>
        /// Extended (application) properties (Company, Manager, etc.).
        /// </summary>
        public ExcelApplicationProperties ApplicationProperties { get; internal set; } = null!;

        /// <summary>
        /// Gets the custom document properties, by case-insensitive name. They are written when the workbook saves.
        /// </summary>
        public OfficeCustomPropertyCollection CustomProperties => _customPropertyCollection ??= new OfficeCustomPropertyCollection(CustomPropertyStore);

        private OfficeCustomPropertyCollection? _customPropertyCollection;
        private ExcelCustomPropertyStore? _customPropertyStore;

        internal ExcelCustomPropertyStore CustomPropertyStore => _customPropertyStore ??= new ExcelCustomPropertyStore(this);

        /// <summary>Binds the core properties to the workbook's package; called when the package opens or reopens.</summary>
        internal void InitializeDocumentProperties() => Properties = new OfficeDocumentProperties(new ExcelCorePropertyStore(this));

        /// <summary>
        /// FileOpenAccess of the document
        /// </summary>
        public FileAccess FileOpenAccess => _deferredWorkbook != null
            ? (_deferredReadOnly ? FileAccess.Read : FileAccess.ReadWrite)
            : ExcelPartRef.Workbook(this).IsReadOnly ? FileAccess.Read : FileAccess.ReadWrite;

        /// <summary>Gets whether the workbook was loaded for reading or editing.</summary>
        public OfficeDocumentAccessMode AccessMode => FileOpenAccess == FileAccess.Read
            ? OfficeDocumentAccessMode.ReadOnly
            : OfficeDocumentAccessMode.ReadWrite;

        /// <summary>Gets the persistence policy selected when the workbook was created or loaded.</summary>
        public OfficeDocumentPersistenceMode PersistenceMode => _persistenceMode;
    }
}
