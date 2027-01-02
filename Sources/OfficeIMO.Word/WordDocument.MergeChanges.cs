using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>
    /// Combines this document with changes someone else made to a copy of it. Changes to different paragraphs, table cells,
    /// notes, comments and styles are put together in a new document, which the caller owns. None of the three documents is
    /// changed.
    /// </summary>
    /// <param name="ancestor">The version both started from.</param>
    /// <param name="incoming">The other changed version.</param>
    /// <param name="cancellationToken">Cancels the merge.</param>
    /// <exception cref="OfficeMergeConflictException">Both versions changed the same content, or added text at the same place; the exception lists every place.</exception>
    public WordDocument MergeChanges(WordDocument ancestor, WordDocument incoming, CancellationToken cancellationToken = default) {
        if (ancestor == null) throw new ArgumentNullException(nameof(ancestor));
        if (incoming == null) throw new ArgumentNullException(nameof(incoming));
        // A document opened read-only can't be saved, but it can be read.
        byte[] Bytes(WordDocument document) => document.FileOpenAccess == FileAccess.Read ? document.CreatePackageSnapshot() : document.ToBytes(new WordSaveOptions { Password = null }, cancellationToken);
        return Load(new MemoryStream(OfficePackageMerge.Run(new WordMergeFormat(), Bytes(ancestor), Bytes(this), Bytes(incoming), cancellationToken)));
    }
}
