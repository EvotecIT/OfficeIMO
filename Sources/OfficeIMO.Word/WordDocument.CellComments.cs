using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Xml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Adds root comments across body table cells, allocating identities and saving comment parts once per batch.</summary>
    /// <remarks>Targets must belong to this document's body. Invalid targets or text and pre-commit cancellation leave the batch unapplied.
    /// Existing cell content is retained. Replies and resolved state are managed through the returned comments.</remarks>
    public IReadOnlyList<WordComment> AddCellComments(IEnumerable<WordCellComment> comments,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(comments);
        cancellationToken.ThrowIfCancellationRequested();
        var definitions = new List<WordCellComment>();
        foreach (WordCellComment definition in comments) {
            cancellationToken.ThrowIfCancellationRequested();
            if (definition == null) throw new ArgumentException("A cell comment cannot be null.", nameof(comments));
            if (!WordCellComment.CanPreserveText(definition.Text))
                throw new ArgumentException("The comment text cannot be preserved by the plain-text paragraph owner.", nameof(comments));
            XmlConvert.VerifyXmlChars(definition.Author);
            XmlConvert.VerifyXmlChars(definition.Initials);
            definitions.Add(definition);
        }
        if (definitions.Count == 0) return Array.Empty<WordComment>();

        OfficeXmlNode body = WordPackageView.For(this).Main?.Root.WChild("body") ?? default;
        foreach (WordCellComment definition in definitions) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!ReferenceEquals(definition.Cell.Document, this) || body.IsNone ||
                definition.Cell.CellNode.Ancestor(W, "body") != body)
                throw new ArgumentException("A comment target must be an attached cell in this document's body.", nameof(comments));
        }

        // Inspect existing parts without creating them, so preflight failure has no package side effects.
        OfficeXmlNode existing = WordComment.GetCommentRoot(this, extended: false, create: false);
        OfficeXmlNode existingEx = WordComment.GetCommentRoot(this, extended: true, create: false);
        long maximumId = 0;
        WordCommentIdentityPlan identities = WordCommentIdentityPlan.Prepare(existing, existingEx, cancellationToken);
        uint maximumParagraphId = identities.LastParagraphIdentifier;
        foreach (OfficeXmlNode comment in existing.WElements("comment")) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!long.TryParse(comment.WAttr("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long identifier)
                || identifier > int.MaxValue)
                throw new InvalidOperationException("An existing comment identifier is outside the supported integer range.");
            maximumId = Math.Max(maximumId, identifier);
        }
        if (maximumId > int.MaxValue - definitions.Count || (ulong)maximumParagraphId + (uint)definitions.Count > uint.MaxValue)
            throw new InvalidOperationException("The comment identity range is exhausted.");

        var prepared = new List<(WordComment Comment, OfficeXmlNode First, OfficeXmlNode Last)>(definitions.Count);
        for (int index = 0; index < definitions.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            WordCellComment definition = definitions[index];
            OfficeXmlNode[] paragraphs = definition.Cell.CellNode.WElements("p").ToArray();
            if (paragraphs.Length == 0)
                throw new ArgumentException("A comment target must contain a direct paragraph.", nameof(comments));
            string id = (maximumId + index + 1).ToString(CultureInfo.InvariantCulture);
            string paragraphId = (maximumParagraphId + (uint)index + 1).ToString("X8", CultureInfo.InvariantCulture);
            prepared.Add((WordComment.CreateDetached(this, definition, id, paragraphId), paragraphs[0], paragraphs[paragraphs.Length - 1]));
        }
        cancellationToken.ThrowIfCancellationRequested();
        OfficeXmlNode destination = WordComment.GetCommentRoot(this, extended: false, create: true);
        OfficeXmlNode destinationEx = WordComment.GetCommentRoot(this, extended: true, create: true);
        identities.Apply(destinationEx);
        for (int index = 0; index < prepared.Count; index++) {
            var item = prepared[index];
            item.Comment.AppendTo(destination, destinationEx);
            definitions[index].Cell.ParentTable.InsertComment(item.Comment, item.First, item.Last, item.Last);
        }
        _ownedModel?.MarkChanged();
        return prepared.Select(item => item.Comment).ToArray();

    }
}
