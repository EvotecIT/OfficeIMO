namespace OfficeIMO.Visio {
    public partial class VisioPage {
        /// <summary>Removes a layer from the page and from the layer membership of every shape and connector on it.</summary>
        /// <param name="layer">Layer to remove.</param>
        /// <returns><see langword="true"/> when the layer belonged to this page.</returns>
        public bool RemoveLayer(VisioLayer layer) {
            ArgumentNullException.ThrowIfNull(layer);
            if (!_layers.Remove(layer)) return false;
            foreach (VisioShape shape in this.AllShapes()) RemoveLayerName(shape.LayerNames, layer);
            foreach (VisioConnector connector in _connectors) RemoveLayerName(connector.LayerNames, layer);
            return true;
        }

        private static void RemoveLayerName(VisioLayerNameCollection names, VisioLayer layer) {
            names.Remove(layer.Name);
            names.Remove(layer.NameU);
        }

        /// <summary>
        /// Groups top-level shapes of this page into a new group shape sized to their combined bounds. The shapes keep their
        /// position on the page and become the group's children in the order given.
        /// </summary>
        /// <param name="shapes">Top-level shapes on this page. At least one is required.</param>
        /// <param name="name">Optional group name.</param>
        /// <returns>The new group shape, placed where the first grouped shape was.</returns>
        public VisioShape GroupShapes(IEnumerable<VisioShape> shapes, string? name = null) {
            ArgumentNullException.ThrowIfNull(shapes);
            List<VisioShape> members = shapes.Distinct().ToList();
            if (members.Count == 0) throw new ArgumentException("At least one shape is required to form a group.", nameof(shapes));
            foreach (VisioShape member in members) {
                ArgumentNullException.ThrowIfNull(member, nameof(shapes));
                if (!_shapes.Contains(member)) throw new InvalidOperationException("Only top-level shapes of this page can be grouped.");
            }

            double left = double.PositiveInfinity, bottom = double.PositiveInfinity, right = double.NegativeInfinity, top = double.NegativeInfinity;
            foreach (VisioShape member in members) {
                (double memberLeft, double memberBottom, double memberRight, double memberTop) = member.GetBoundsInches();
                left = Math.Min(left, memberLeft);
                bottom = Math.Min(bottom, memberBottom);
                right = Math.Max(right, memberRight);
                top = Math.Max(top, memberTop);
            }

            double width = right - left, height = top - bottom;
            var group = new VisioShape(NextId(), left + width / 2D, bottom + height / 2D, width, height, string.Empty) {
                Type = "Group",
                Name = name
            };
            int insertAt = members.Select(member => _shapes.IndexOf(member)).Min();
            foreach (VisioShape member in members) _shapeCollection.Remove(member);
            _shapeCollection.Insert(insertAt, group);
            foreach (VisioShape member in members) {
                // Group children are positioned in the group's local frame, whose origin is its lower-left corner.
                member.PinXInches -= left;
                member.PinYInches -= bottom;
                group.ChildList.Add(member);
            }

            return group;
        }

        /// <summary>Adds a page-level native Visio comment.</summary>
        /// <param name="text">Comment text.</param>
        /// <param name="authorName">Author name, or null for <see cref="VisioCommentOptions.AuthorName"/>.</param>
        /// <param name="authorInitials">Author initials, or null for <see cref="VisioCommentOptions.AuthorInitials"/>.</param>
        /// <param name="options">Optional comment metadata.</param>
        public VisioComment AddComment(string text, string? authorName = null, string? authorInitials = null, VisioCommentOptions? options = null) {
            VisioComment comment = CreateComment(text, authorName, authorInitials, options);
            _comments.Add(comment);
            return comment;
        }

        /// <summary>Adds a native Visio comment to a shape on this page.</summary>
        /// <param name="target">Shape the comment refers to.</param>
        /// <param name="text">Comment text.</param>
        /// <param name="authorName">Author name, or null for <see cref="VisioCommentOptions.AuthorName"/>.</param>
        /// <param name="authorInitials">Author initials, or null for <see cref="VisioCommentOptions.AuthorInitials"/>.</param>
        /// <param name="options">Optional comment metadata.</param>
        public VisioComment AddComment(VisioShape target, string text, string? authorName = null, string? authorInitials = null, VisioCommentOptions? options = null) {
            ArgumentNullException.ThrowIfNull(target);
            if (GetShape(target.Id) != target) throw new InvalidOperationException("The comment target must belong to the page.");
            return AddTargetedComment(target.Id, text, authorName, authorInitials, options);
        }

        /// <summary>Adds a native Visio comment to a connector on this page.</summary>
        /// <param name="target">Connector the comment refers to.</param>
        /// <param name="text">Comment text.</param>
        /// <param name="authorName">Author name, or null for <see cref="VisioCommentOptions.AuthorName"/>.</param>
        /// <param name="authorInitials">Author initials, or null for <see cref="VisioCommentOptions.AuthorInitials"/>.</param>
        /// <param name="options">Optional comment metadata.</param>
        public VisioComment AddComment(VisioConnector target, string text, string? authorName = null, string? authorInitials = null, VisioCommentOptions? options = null) {
            ArgumentNullException.ThrowIfNull(target);
            if (!_connectors.Contains(target)) throw new InvalidOperationException("The comment target must belong to the page.");
            return AddTargetedComment(target.Id, text, authorName, authorInitials, options);
        }

        /// <summary>Adds a reply to a comment on this page, keeping both in one thread.</summary>
        /// <param name="parent">Comment being answered.</param>
        /// <param name="text">Reply text.</param>
        /// <param name="author">Reply author.</param>
        /// <param name="options">Optional comment metadata.</param>
        public VisioComment ReplyToComment(VisioComment parent, string text, VisioCommentAuthor author, VisioCommentOptions? options = null) {
            ArgumentNullException.ThrowIfNull(parent);
            ArgumentNullException.ThrowIfNull(author);
            if (!_comments.Contains(parent)) throw new InvalidOperationException("The comment does not exist on the page.");
            string threadId = string.IsNullOrWhiteSpace(parent.ThreadId)
                ? "visio-thread-" + parent.Id.ToString(System.Globalization.CultureInfo.InvariantCulture)
                : parent.ThreadId!;
            parent.ThreadId = threadId;
            VisioComment reply = CreateComment(text, author.Name, author.Initials, options);
            reply.AuthorResolutionId = author.ResolutionId;
            reply.ShapeId = parent.ShapeId;
            reply.ThreadId = threadId;
            reply.ParentCommentId = parent.Id;
            _comments.Add(reply);
            return reply;
        }

        /// <summary>Gets a comment by its page-scoped identifier, or null when there is none.</summary>
        /// <param name="commentId">Page-scoped comment identifier.</param>
        public VisioComment? GetComment(int commentId) => _comments.FirstOrDefault(comment => comment.Id == commentId);

        /// <summary>Returns the comments that refer to a shape or connector identifier.</summary>
        /// <param name="shapeId">Shape or connector identifier.</param>
        public IReadOnlyList<VisioComment> GetComments(string shapeId) {
            ArgumentException.ThrowIfNullOrWhiteSpace(shapeId);
            return _comments.Where(comment => string.Equals(comment.ShapeId, shapeId, StringComparison.Ordinal)).ToList();
        }

        /// <summary>Returns root-and-reply comment threads in creation order.</summary>
        public IReadOnlyList<VisioCommentThread> GetCommentThreads() {
            Dictionary<int, VisioComment> byId = _comments.ToDictionary(comment => comment.Id);
            return _comments
                .GroupBy(comment => GetEffectiveThreadId(comment, byId), StringComparer.Ordinal)
                .Select(group => {
                    List<VisioComment> comments = group.OrderBy(comment => comment.CreatedAt).ThenBy(comment => comment.Id).ToList();
                    VisioComment root = comments.FirstOrDefault(comment => !comment.ParentCommentId.HasValue) ?? comments[0];
                    return new VisioCommentThread(group.Key, root, comments);
                })
                .OrderBy(thread => thread.Root.CreatedAt)
                .ThenBy(thread => thread.Root.Id)
                .ToList();
        }

        /// <summary>Removes a comment and its replies from the page.</summary>
        /// <param name="comment">Comment to remove.</param>
        /// <returns><see langword="true"/> when the comment belonged to this page.</returns>
        public bool RemoveComment(VisioComment comment) {
            ArgumentNullException.ThrowIfNull(comment);
            if (!_comments.Contains(comment)) return false;
            RemoveCommentAndReplies(comment.Id);
            return true;
        }

        /// <summary>Removes every comment, with its replies, that refers to a shape or connector identifier.</summary>
        /// <param name="shapeId">Shape or connector identifier.</param>
        /// <returns>The number of comments removed, replies included.</returns>
        public int RemoveComments(string shapeId) {
            int before = _comments.Count;
            foreach (VisioComment comment in GetComments(shapeId)) {
                if (_comments.Contains(comment)) RemoveCommentAndReplies(comment.Id);
            }

            return before - _comments.Count;
        }

        private VisioComment AddTargetedComment(string targetId, string text, string? authorName, string? authorInitials, VisioCommentOptions? options) {
            VisioComment comment = CreateComment(text, authorName, authorInitials, options);
            comment.ShapeId = targetId;
            _comments.Add(comment);
            return comment;
        }

        private static string GetEffectiveThreadId(VisioComment comment, IReadOnlyDictionary<int, VisioComment> byId) {
            if (!string.IsNullOrWhiteSpace(comment.ThreadId)) return comment.ThreadId!;
            VisioComment current = comment;
            var visited = new HashSet<int>();
            while (current.ParentCommentId.HasValue && visited.Add(current.Id) &&
                   byId.TryGetValue(current.ParentCommentId.Value, out VisioComment? parent)) current = parent;
            return "visio-thread-" + current.Id.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private void RemoveCommentAndReplies(int rootId) {
            var ids = new HashSet<int> { rootId };
            bool changed;
            do {
                changed = false;
                foreach (VisioComment candidate in _comments) {
                    if (candidate.ParentCommentId.HasValue && ids.Contains(candidate.ParentCommentId.Value) && ids.Add(candidate.Id)) changed = true;
                }
            } while (changed);
            _comments.RemoveAll(comment => ids.Contains(comment.Id));
        }

        private VisioComment CreateComment(string text, string? authorName, string? authorInitials, VisioCommentOptions? options) {
            ArgumentNullException.ThrowIfNull(text);
            VisioCommentOptions effectiveOptions = options ?? new VisioCommentOptions();
            int nextId = 1;
            HashSet<int> usedIds = new(_comments.Select(comment => comment.Id));
            while (usedIds.Contains(nextId)) nextId++;
            return new VisioComment(text) {
                Id = nextId,
                AuthorName = authorName ?? effectiveOptions.AuthorName,
                AuthorInitials = authorInitials ?? effectiveOptions.AuthorInitials,
                AuthorResolutionId = effectiveOptions.AuthorResolutionId,
                CreatedAt = effectiveOptions.CreatedAt ?? DateTimeOffset.UtcNow,
                EditedAt = effectiveOptions.EditedAt,
                Done = effectiveOptions.Done,
                AutoCommentType = effectiveOptions.AutoCommentType
            };
        }
    }
}
