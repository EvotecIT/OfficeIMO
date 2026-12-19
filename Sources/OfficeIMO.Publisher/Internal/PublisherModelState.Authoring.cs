using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

internal sealed partial class PublisherModelState {
    internal PublisherModelState AddPage(bool isMaster, string name, uint? masterId, CancellationToken token, out uint id) {
        token.ThrowIfCancellationRequested();
        if (_publication.Pages.Count >= _decoded.Options.MaxPages) throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxPages), _decoded.Options.MaxPages, message: "Publisher page limit exceeded.");
        PublisherStoryEditor.ValidatePageName(name, _decoded.Options);
        if (_publication.Pages.Sum(page => (long)page.Name.Length) + name.Length > _decoded.Options.Limits.MaxTextCharacters)
            throw PublisherStoryEditor.TextLimit(_decoded.Options, "Publication page names exceed the configured character limit.");
        return WithPublication(_publication.AddPage(isMaster, name, masterId, out id));
    }

    internal PublisherModelState SetPageMaster(uint pageId, uint? masterId) =>
        WithPublication(_publication.SetPageMaster(pageId, masterId));

    internal PublisherModelState AddMasterPagePair(string name, CancellationToken token, out uint leftId, out uint rightId) {
        token.ThrowIfCancellationRequested();
        if ((long)_publication.Pages.Count + 2 > _decoded.Options.MaxPages) throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, nameof(PublisherLoadOptions.MaxPages), _decoded.Options.MaxPages, message: "Publisher page limit exceeded.");
        PublisherStoryEditor.ValidatePageName(name, _decoded.Options);
        if (_publication.Pages.Sum(page => (long)page.Name.Length) + 2L * name.Length > _decoded.Options.Limits.MaxTextCharacters)
            throw PublisherStoryEditor.TextLimit(_decoded.Options, "Publication page names exceed the configured character limit.");
        return WithPublication(_publication.AddMasterPagePair(name, out leftId, out rightId));
    }

    internal PublisherModelState AddTextFrame(uint pageId, double x, double y, double width, double height,
        IReadOnlyList<OfficeRichTextParagraph> paragraphs, CancellationToken token, out uint id) {
        token.ThrowIfCancellationRequested();
        if ((long)SourceObjectCount + _publication.AuthoredObjectCount >= _decoded.Options.Limits.MaxItems)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Publisher, "MaxItems", _decoded.Options.Limits.MaxItems, message: "Publisher current object limit exceeded.");
        return WithPublication(_publication.AddTextFrame(pageId, x, y, width, height, paragraphs, _decoded.Options, token, out id));
    }
}
