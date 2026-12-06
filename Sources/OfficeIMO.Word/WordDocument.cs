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
        internal int? _tableOfContentIndex;
        internal WordTableOfContentsStyle? _tableOfContentStyle;
        // The table of contents this instance created, refreshed on save; loaded TOCs keep their stored entries.
        internal WordTableOfContent? _generatedTableOfContent;
        private bool _tableOfContentUpdateQueued;
        private bool _tableOfContentEnabledUpdateFieldsOnOpen;
        private bool _tableNormalizationRequired = true;
        private bool _disposed;
        private DocumentPersistenceMode _persistenceMode = DocumentPersistenceMode.Explicit;
    }
}
