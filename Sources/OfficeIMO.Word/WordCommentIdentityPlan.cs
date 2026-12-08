using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Prepares stable identities for legacy roots before appending modern comment metadata.</summary>
internal sealed class WordCommentIdentityPlan {
    private readonly List<(OfficeXmlNode Paragraph, string Identifier, OfficeXmlNode Extension)> _updates = new();
    internal uint LastParagraphIdentifier { get; private set; }
    internal bool HasChanges => _updates.Count > 0;

    internal static WordCommentIdentityPlan Prepare(OfficeXmlNode comments, OfficeXmlNode commentsEx,
        CancellationToken cancellationToken = default) {
        var plan = new WordCommentIdentityPlan();
        OfficeXmlNode[] roots = comments.WElements("comment").ToArray();
        OfficeXmlNode[] extensions = commentsEx.Elements(WordXml.W15, "commentEx").ToArray();
        var index = WordComment.IndexCommentExByParagraphId(extensions);
        var owners = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
        var assignedIdentifiers = new HashSet<string>(StringComparer.Ordinal);
        foreach (OfficeXmlNode root in roots) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (OfficeXmlNode paragraph in root.WElements("p")) plan.Observe(paragraph.Attr(WordXml.W14, "paraId"));
            string? identifier = WordComment.GetCommentParagraphId(root);
            if (identifier != null && !assignedIdentifiers.Add(identifier))
                throw new InvalidOperationException("Existing comment paragraph identities are ambiguous.");
            if (identifier != null && index.TryGetValue(identifier, out OfficeXmlNode extension)) {
                if (owners.ContainsKey(extension))
                    throw new InvalidOperationException("Existing comment identities are ambiguous.");
                owners.Add(extension, root);
            }
        }
        foreach (OfficeXmlNode extension in extensions) {
            cancellationToken.ThrowIfCancellationRequested();
            plan.Observe(extension.Attr(WordXml.W15, "paraId"));
        }
        for (int position = 0; position < roots.Length; position++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeXmlNode root = roots[position];
            if (WordComment.GetCommentParagraphId(root) != null) continue;
            OfficeXmlNode paragraph = WordComment.GetCommentIdentityParagraph(root);
            if (paragraph.IsNone) throw new InvalidOperationException("An existing comment must contain a paragraph.");
            OfficeXmlNode extension = WordComment.FindCommentExForComment(root, extensions, index, position);
            if (!extension.IsNone) {
                if (owners.ContainsKey(extension))
                    throw new InvalidOperationException("Existing legacy comment metadata has an ambiguous owner.");
                owners.Add(extension, root);
            }
            string? identifier = extension.Attr(WordXml.W15, "paraId");
            if (string.IsNullOrWhiteSpace(identifier)) {
                if (plan.LastParagraphIdentifier == uint.MaxValue)
                    throw new InvalidOperationException("The comment paragraph identity range is exhausted.");
                identifier = (++plan.LastParagraphIdentifier).ToString("X8", CultureInfo.InvariantCulture);
            }
            if (!assignedIdentifiers.Add(identifier!))
                throw new InvalidOperationException("Existing legacy comment identities are ambiguous.");
            plan._updates.Add((paragraph, identifier!, extension));
        }
        return plan;
    }

    internal void Apply(OfficeXmlNode commentsEx) {
        foreach (var update in _updates) {
            WordComment.SetParagraphId(update.Paragraph, update.Identifier);
            OfficeXmlNode extension = update.Extension.IsNone ? WordComment.AppendCommentExtension(commentsEx) : update.Extension;
            WordComment.SetMetadata(extension, "paraId", update.Identifier);
        }
    }

    private void Observe(string? identifier) {
        if (uint.TryParse(identifier, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint value))
            LastParagraphIdentifier = Math.Max(LastParagraphIdentifier, value);
    }
}
