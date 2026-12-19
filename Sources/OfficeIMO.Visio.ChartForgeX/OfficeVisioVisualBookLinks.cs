using OfficeIMO.Visio;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

/// <summary>
/// Describes navigation between two native entities on different pages in a Visio book.
/// Page numbers are one-based so they can be used directly with report page indexes.
/// </summary>
public sealed class OfficeVisioVisualBookLink {
    /// <summary>Creates a cross-page link between two projected entity identifiers.</summary>
    public OfficeVisioVisualBookLink(
        int sourcePageNumber,
        string sourceEntityId,
        int targetPageNumber,
        string targetEntityId,
        string? relationshipId = null) {
        SourcePageNumber = sourcePageNumber;
        SourceEntityId = sourceEntityId;
        TargetPageNumber = targetPageNumber;
        TargetEntityId = targetEntityId;
        RelationshipId = relationshipId;
    }

    /// <summary>Gets the one-based page containing the source entity.</summary>
    public int SourcePageNumber { get; }

    /// <summary>Gets the projected source shape identifier.</summary>
    public string SourceEntityId { get; }

    /// <summary>Gets the one-based page containing the target entity.</summary>
    public int TargetPageNumber { get; }

    /// <summary>Gets the projected target shape identifier.</summary>
    public string TargetEntityId { get; }

    /// <summary>Gets the optional source relationship identifier retained with navigation metadata.</summary>
    public string? RelationshipId { get; }

    /// <summary>Gets or sets the forward-link description. A page and entity description is generated when omitted.</summary>
    public string? Description { get; set; }

    /// <summary>Gets or sets the reciprocal-link description. A page and entity description is generated when omitted.</summary>
    public string? ReturnDescription { get; set; }
}

/// <summary>Configures a native Visio book: the options for every page and bounded cross-page navigation.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeVisioVisualBookOptions {
    private IList<OfficeVisioVisualBookLink> _links = new List<OfficeVisioVisualBookLink>();

    /// <summary>Gets or sets the projection options applied to every page. Null uses the defaults; each page takes its name from its envelope title.</summary>
    public OfficeVisioVisualOptions? PageOptions { get; set; }

    /// <summary>Gets or sets the cross-page links to add as navigation. Empty by default.</summary>
    public IList<OfficeVisioVisualBookLink> Links {
        get => _links;
        set => _links = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Gets or sets the maximum distinct page links attached to one entity. The default is 12.</summary>
    public int MaxNavigationLinksPerEntity { get; set; } = 12;

    /// <summary>Gets or sets the maximum requested cross-page links read for one book. The default is 10,000.</summary>
    public int MaxRequestedLinks { get; set; } = 10_000;

    /// <summary>Gets or sets the maximum distinct relationship identifiers retained per navigation. The default is 64.</summary>
    public int MaxRelationshipIdsPerNavigation { get; set; } = 64;

    /// <summary>Gets or sets the maximum total relationship identifier characters retained per navigation. The default is 4,096.</summary>
    public int MaxRelationshipIdCharactersPerNavigation { get; set; } = 4_096;

    /// <summary>Gets or sets whether every forward link also adds a link back from the target entity. The default is true.</summary>
    public bool IncludeReturnLinks { get; set; } = true;

    /// <summary>Gets or sets whether navigation targets, relationship identifiers, and omitted counts are retained as Shape Data. The default is true.</summary>
    public bool IncludeNavigationShapeData { get; set; } = true;

    internal void Validate() {
        if (MaxNavigationLinksPerEntity < 1) {
            throw new ArgumentOutOfRangeException(nameof(MaxNavigationLinksPerEntity), "The per-entity navigation limit must be positive.");
        }
        if (MaxRequestedLinks < 1)
            throw new ArgumentOutOfRangeException(nameof(MaxRequestedLinks), "The requested link limit must be positive.");
        if (MaxRelationshipIdsPerNavigation < 1)
            throw new ArgumentOutOfRangeException(nameof(MaxRelationshipIdsPerNavigation), "The relationship identifier count limit must be positive.");
        if (MaxRelationshipIdCharactersPerNavigation < 1)
            throw new ArgumentOutOfRangeException(nameof(MaxRelationshipIdCharactersPerNavigation), "The relationship identifier character limit must be positive.");
        if (Links.Count > MaxRequestedLinks)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, nameof(MaxRequestedLinks), MaxRequestedLinks, Links.Count, "The book exceeds MaxRequestedLinks.");
    }
}

/// <summary>Describes one internal page hyperlink applied to a projected Visio entity.</summary>
public sealed class OfficeVisioVisualBookNavigationResult {
    internal OfficeVisioVisualBookNavigationResult(
        int sourcePageNumber,
        string sourceEntityId,
        int targetPageNumber,
        string targetEntityId,
        IReadOnlyList<string> relationshipIds,
        bool isReturnLink,
        VisioHyperlink hyperlink) {
        SourcePageNumber = sourcePageNumber;
        SourceEntityId = sourceEntityId;
        TargetPageNumber = targetPageNumber;
        TargetEntityId = targetEntityId;
        RelationshipIds = relationshipIds;
        IsReturnLink = isReturnLink;
        Hyperlink = hyperlink;
    }

    /// <summary>Gets the one-based page containing the linked entity.</summary>
    public int SourcePageNumber { get; }

    /// <summary>Gets the linked entity identifier.</summary>
    public string SourceEntityId { get; }

    /// <summary>Gets the one-based destination page.</summary>
    public int TargetPageNumber { get; }

    /// <summary>Gets the destination entity identifier.</summary>
    public string TargetEntityId { get; }

    /// <summary>Gets source relationship identifiers represented by this deduplicated navigation link.</summary>
    public IReadOnlyList<string> RelationshipIds { get; }

    /// <summary>Gets whether this navigation was generated as a reciprocal return link.</summary>
    public bool IsReturnLink { get; }

    /// <summary>Gets the native ShapeSheet hyperlink row.</summary>
    public VisioHyperlink Hyperlink { get; }
}
