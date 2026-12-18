using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides functionality for creating, loading and manipulating Word documents.
    /// </summary>
    /// <example>
    /// <code language="csharp">
    /// using OfficeIMO.Word;
    ///
    /// using var document = WordDocument.Create();
    /// document.AddParagraph("Hello from OfficeIMO.");
    /// document.Save("hello.docx");
    /// </code>
    /// </example>
    public sealed partial class WordDocument : IDisposable, IAsyncDisposable {
        private WordDocument() { }

        internal int? _tableOfContentIndex;
        internal WordTableOfContentsStyle? _tableOfContentStyle;
        // The table of contents this instance created, refreshed on save; loaded TOCs keep their stored entries.
        internal WordTableOfContents? _generatedTableOfContent;
        private bool _tableOfContentUpdateQueued;
        private bool _tableOfContentEnabledUpdateFieldsOnOpen;
        // Set when this instance creates, merges or hands out tables for editing; a loaded document keeps its tables as stored.
        private bool _tableNormalizationRequired;
        private bool _disposed;
        private OfficeDocumentPersistenceMode _persistenceMode = OfficeDocumentPersistenceMode.Explicit;
    }
}
