namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>The slide's modern threaded comments.</summary>
        public IReadOnlyList<PowerPointModernComment> Comments => OwnerDocument.GetModernComments(this);

        /// <summary>The slide's classic comments, the kind binary PPT files also store.</summary>
        public IReadOnlyList<PowerPointClassicComment> ClassicComments => OwnerDocument.GetClassicComments(this);

        /// <summary>Adds a modern threaded comment to the slide.</summary>
        /// <param name="text">The comment text.</param>
        /// <param name="author">The comment author.</param>
        /// <param name="status">The review status.</param>
        /// <param name="x">The horizontal position of the comment marker.</param>
        /// <param name="y">The vertical position of the comment marker.</param>
        /// <param name="created">The creation time, or null for now.</param>
        public PowerPointModernComment AddComment(string text, PowerPointCommentAuthor author,
            PowerPointModernCommentStatus status = PowerPointModernCommentStatus.Active,
            OfficeLength x = default, OfficeLength y = default, DateTimeOffset? created = null) =>
            OwnerDocument.AddModernComment(this, author, text, status, x, y, created);

        /// <summary>Adds a classic comment, which round-trips through PPTX and binary PPT.</summary>
        /// <param name="text">The comment text.</param>
        /// <param name="author">The comment author.</param>
        /// <param name="x">The horizontal position of the comment marker.</param>
        /// <param name="y">The vertical position of the comment marker.</param>
        /// <param name="created">The creation time, or null for now.</param>
        public PowerPointClassicComment AddClassicComment(string text, PowerPointCommentAuthor author,
            OfficeLength x = default, OfficeLength y = default, DateTimeOffset? created = null) =>
            OwnerDocument.AddClassicComment(this, author, text, x, y, created);
    }
}
