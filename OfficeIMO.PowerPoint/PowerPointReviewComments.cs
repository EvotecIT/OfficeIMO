using System.Globalization;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using P = DocumentFormat.OpenXml.Presentation;
using P188 = DocumentFormat.OpenXml.Office2021.PowerPoint.Comment;

namespace OfficeIMO.PowerPoint {
    /// <summary>Identity used when creating or reassigning a PowerPoint review comment.</summary>
    public sealed class PowerPointCommentAuthor {
        /// <summary>Creates a review author identity.</summary>
        public PowerPointCommentAuthor(string name, string? initials = null,
            string? userId = null, string? providerId = null)
            : this(name, initials, userId, providerId,
                synthesizeMissingInitials: true) {
        }

        private PowerPointCommentAuthor(string name, string? initials,
            string? userId, string? providerId,
            bool synthesizeMissingInitials,
            bool preserveClassicInitials = false) {
            if (name != null) {
                PowerPointXmlValueValidator.ValidateCharacters(name,
                    nameof(name), "Author name");
            }
            if (initials != null) {
                PowerPointXmlValueValidator.ValidateCharacters(initials,
                    nameof(initials), "Author initials");
            }
            if (userId != null) {
                PowerPointXmlValueValidator.ValidateCharacters(userId,
                    nameof(userId), "Author user identifier");
            }
            if (providerId != null) {
                PowerPointXmlValueValidator.ValidateCharacters(providerId,
                    nameof(providerId), "Author provider identifier");
            }
            if (string.IsNullOrWhiteSpace(name)) {
                throw new ArgumentException("Author name cannot be empty.",
                    nameof(name));
            }
            string normalizedName = name!.Trim();
            string? suppliedInitials = string.IsNullOrWhiteSpace(initials)
                ? null : initials!.Trim();
            string normalizedInitials = suppliedInitials
                ?? CreateInitials(normalizedName);
            string? normalizedUserId = string.IsNullOrWhiteSpace(userId)
                ? null : userId!.Trim();
            string? normalizedProviderId = string.IsNullOrWhiteSpace(providerId)
                ? null : providerId!.Trim();
            Name = normalizedName;
            Initials = normalizedInitials;
            ClassicInitials = preserveClassicInitials
                ? initials?.Trim()
                : normalizedInitials;
            ModernInitials = synthesizeMissingInitials
                ? normalizedInitials : suppliedInitials;
            UserId = normalizedUserId;
            ProviderId = normalizedProviderId;
        }

        /// <summary>Display name.</summary>
        public string Name { get; }
        /// <summary>Short initials displayed by classic review surfaces.</summary>
        public string Initials { get; }
        internal string? ClassicInitials { get; }
        internal string? ModernInitials { get; }
        /// <summary>Optional modern author identity.</summary>
        public string? UserId { get; }
        /// <summary>Optional modern identity provider.</summary>
        public string? ProviderId { get; }

        internal static PowerPointCommentAuthor FromImportedModern(
            string name, string? initials, string? userId,
            string? providerId) => new PowerPointCommentAuthor(name,
                initials, userId, providerId,
                synthesizeMissingInitials: false);

        internal static PowerPointCommentAuthor FromImportedClassic(
            string name, string? initials) => new PowerPointCommentAuthor(name,
                initials, userId: null, providerId: null,
                synthesizeMissingInitials: true,
                preserveClassicInitials: true);

        private static string CreateInitials(string name) {
            string[] words = name.Split(new[] { ' ', '\t' },
                StringSplitOptions.RemoveEmptyEntries);
            if (words.Length == 0) return "?";
            return string.Concat(words.Take(2)
                    .Select(word => StringInfo.GetNextTextElement(word)))
                .ToUpperInvariant();
        }
    }

    /// <summary>Status of a modern threaded PowerPoint comment or reply.</summary>
    public enum PowerPointModernCommentStatus {
        /// <summary>The review item is active.</summary>
        Active,
        /// <summary>The review item has been resolved.</summary>
        Resolved,
        /// <summary>The review item has been closed.</summary>
        Closed
    }

    /// <summary>Editable classic PowerPoint comment.</summary>
    public sealed partial class PowerPointClassicComment {
        private readonly PowerPointDocument _presentation;
        private readonly PowerPointSlide _slide;
        private readonly P.Comment? _comment;
        private readonly PowerPointClassicCommentListBinding? _ownedComments;
        private readonly int _ownedIndex;

        internal PowerPointClassicComment(PowerPointDocument presentation,
            PowerPointSlide slide, P.Comment comment) {
            _presentation = presentation;
            _slide = slide;
            _comment = comment;
        }

        internal PowerPointClassicComment(PowerPointDocument presentation, PowerPointSlide slide, PowerPointClassicCommentListBinding comments,
            int index) {
            _presentation = presentation;
            _slide = slide;
            _ownedComments = comments;
            _ownedIndex = index;
        }

        internal static OfficeXmlNode[] ReadSdkCommentsForBinding(PowerPointSlide slide, string partName) {
            SlideCommentsPart? part = slide.SlidePart.SlideCommentsPart;
            return part?.CommentList is { } list && string.Equals(part.Uri.OriginalString, partName, StringComparison.OrdinalIgnoreCase)
                ? list.Elements<P.Comment>().Select(comment => OfficeXmlNode.FromSdk(comment)).ToArray()
                : Array.Empty<OfficeXmlNode>();
        }

        /// <summary>Per-author comment index stored by PowerPoint.</summary>
        public uint Index {
            get => TryReadOwnedUInt("idx", out uint? index) ? index ?? 0U : RequireAttached().Index?.Value ?? 0U;
        }

        /// <summary>Comment author.</summary>
        public PowerPointCommentAuthor Author {
            get {
                if (TryReadOwnedUInt("authorId", out uint? id) &&
                    _presentation.TryReadClassicCommentAuthor(id, out PowerPointCommentAuthor? author)) {
                    return author!;
                }
                return _presentation.ResolveClassicCommentAuthor(RequireAttached().AuthorId?.Value);
            }
        }

        /// <summary>Visible review text.</summary>
        public string Text {
            get => ReadOwnedText() ?? RequireAttached().Text?.Text ?? string.Empty;
            set {
                PowerPointDocument.ValidateClassicCommentText(
                    value, nameof(value));
                if (!TrySetOwnedText(value)) RequireAttached().Text = new P.Text(value);
            }
        }

        /// <summary>Required creation timestamp.</summary>
        public DateTime? Created {
            get => TryReadOwnedCreated(out DateTime? created) ? created : RequireAttached().DateTime?.Value;
            set {
                if (!value.HasValue) {
                    throw new ArgumentNullException(nameof(value),
                        "Classic comments require a creation timestamp.");
                }
                if (!TrySetOwnedCreated(value.Value)) RequireAttached().DateTime = value.Value;
            }
        }

        /// <summary>Classic comment X position.</summary>
        public OfficeLength X {
            get => PowerPointDocument.ClassicCommentPositionToLength(ReadOwnedPosition("x") ?? RequirePosition().X?.Value ?? 0L);
            set {
                long position = PowerPointDocument.LengthToClassicCommentPosition(value);
                PowerPointDocument.ValidateClassicCommentPosition(
                    position, nameof(value));
                if (!TrySetOwnedPosition("x", position)) RequirePosition().X = position;
            }
        }

        /// <summary>Classic comment Y position.</summary>
        public OfficeLength Y {
            get => PowerPointDocument.ClassicCommentPositionToLength(ReadOwnedPosition("y") ?? RequirePosition().Y?.Value ?? 0L);
            set {
                long position = PowerPointDocument.LengthToClassicCommentPosition(value);
                PowerPointDocument.ValidateClassicCommentPosition(
                    position, nameof(value));
                if (!TrySetOwnedPosition("y", position)) RequirePosition().Y = position;
            }
        }

        /// <summary>Reassigns the comment to an existing or newly created author.</summary>
        public void SetAuthor(PowerPointCommentAuthor author) {
            ArgumentNullException.ThrowIfNull(author);
            if (TryReassignOwnedComment(author)) return;
            P.Comment attached = RequireAttached();
            uint? previousAuthorId = attached.AuthorId?.Value;
            P.CommentAuthor target = _presentation.GetOrCreateClassicCommentAuthor(author);
            if (target.Id?.Value == previousAuthorId) return;
            uint nextIndex = _presentation.AllocateClassicCommentIndex(target);
            attached.AuthorId = target.Id?.Value ?? 0U;
            attached.Index = nextIndex;
            _presentation.RemoveClassicCommentAuthorIfUnused(previousAuthorId);
        }

        /// <summary>Removes this comment from its slide.</summary>
        public void Remove() {
            if (TryRemoveOwnedComment()) return;
            P.Comment comment = RequireAttached();
            uint? authorId = comment.AuthorId?.Value;
            SlideCommentsPart? part = _slide.SlidePart.SlideCommentsPart;
            comment.Remove();
            if (part?.CommentList != null && !part.CommentList.Elements<P.Comment>().Any()) {
                _slide.SlidePart.DeletePart(part);
            }
            _presentation.RemoveClassicCommentAuthorIfUnused(authorId);
        }

        private P.Comment RequireAttached() {
            _presentation.ThrowIfDisposedForCommentApi();
            _presentation.EnsureAttachedCommentSlide(_slide);
            SlideCommentsPart? part = _slide.SlidePart.SlideCommentsPart;
            P.Comment? comment = _comment ?? (_ownedComments?.SdkCommentAt(_ownedIndex).SdkElement as P.Comment);
            if (comment == null || comment.Parent == null
                || part?.CommentList?
                    .Elements<P.Comment>().Contains(comment) != true) {
                throw new InvalidOperationException("The classic comment is no longer attached to the presentation.");
            }
            return comment;
        }

        private P.Position RequirePosition() {
            P.Comment comment = RequireAttached();
            P.Position? position = comment.Position;
            if (position != null) return position;
            position = new P.Position { X = 0L, Y = 0L };
            comment.InsertAt(position, 0);
            return position;
        }

    }

    public sealed partial class PowerPointDocument {
        private const int MaxModernCommentTextLength = 32000;
        private const int MaxModernCommentParagraphCount = 1024;
        /// <summary>Returns editable classic comments for a slide.</summary>
        public IReadOnlyList<PowerPointClassicComment> GetClassicComments(PowerPointSlide slide) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(slide);
            if (TryReadClassicComments(slide) is { } owned) return owned;
            EnsureCommentSlide(slide);
            return (IReadOnlyList<PowerPointClassicComment>)(slide.SlidePart.SlideCommentsPart?
                .CommentList?.Elements<P.Comment>()
                .Select(comment => new PowerPointClassicComment(this, slide, comment)).ToArray()
                ?? Array.Empty<PowerPointClassicComment>());
        }

        /// <summary>Adds a classic comment that can round-trip through PPTX and binary PPT.</summary>
        public PowerPointClassicComment AddClassicComment(PowerPointSlide slide,
            PowerPointCommentAuthor author, string text, OfficeLength x = default, OfficeLength y = default,
            DateTime? created = null) {
            OfficeOpcEditablePackage? package = GetEditableClassicCommentPackage(slide);
            if (package == null) EnsureCommentSlide(slide);
            ArgumentNullException.ThrowIfNull(author);
            ValidateClassicCommentText(text, nameof(text));
            long nativeX = LengthToClassicCommentPosition(x);
            long nativeY = LengthToClassicCommentPosition(y);
            ValidateClassicCommentPosition(nativeX, nameof(x));
            ValidateClassicCommentPosition(nativeY, nameof(y));
            if (package != null && TryAddPackageClassicComment(package, slide, author, text, nativeX, nativeY, created) is { } owned) return owned;
            P.CommentAuthor commentAuthor = GetOrCreateClassicCommentAuthor(author);
            var comment = new P.Comment(
                new P.Position { X = nativeX, Y = nativeY }, new P.Text(text)) {
                AuthorId = commentAuthor.Id?.Value ?? 0U,
                Index = AllocateClassicCommentIndex(commentAuthor),
                DateTime = created ?? DateTime.UtcNow
            };
            SlideCommentsPart? commentsPart = slide.SlidePart.SlideCommentsPart;
            if (commentsPart == null) {
                commentsPart = slide.SlidePart.AddNewPart<SlideCommentsPart>();
                commentsPart.CommentList = new P.CommentList();
            }
            if (commentsPart.CommentList == null) commentsPart.CommentList = new P.CommentList();
            commentsPart.CommentList.Append(comment);
            return new PowerPointClassicComment(this, slide, comment);
        }

        private PowerPointPartRef EnsureModernCommentPart(PowerPointSlide slide, PowerPointPartRef current) {
            if (EditablePackage is { } package) {
                if (!current.IsNone) throw new InvalidDataException("The comment part has no readable comment list.");
                return CreateModernReviewPart(package, slide.PartRef, ModernReviewCommentsRelationship,
                    ModernCommentContentType, "comments/modernComment.xml", "cmLst");
            }
            SlidePart owner = slide.SlidePart;
            PowerPointCommentPart part = current.Current.SdkPart as PowerPointCommentPart ?? owner.AddNewPart<PowerPointCommentPart>();
            part.CommentList ??= new P188.CommentList();
            return PowerPointPartRef.FromSdk(part);
        }

        private PowerPointPartRef EnsureModernAuthorPart(PowerPointPartRef current) {
            if (EditablePackage is { } package) {
                if (!current.IsNone) throw new InvalidDataException("The review part has no readable author list.");
                return CreateModernReviewPart(package, PresentationPartRef, ModernReviewAuthorsRelationship,
                    ModernAuthorsContentType, "authors.xml", "authorLst");
            }
            PresentationPart owner = SdkPresentationPart;
            PowerPointAuthorsPart part = current.Current.SdkPart as PowerPointAuthorsPart ?? owner.AddNewPart<PowerPointAuthorsPart>();
            part.AuthorList ??= new P188.AuthorList();
            return PowerPointPartRef.FromSdk(part);
        }

        internal void ThrowIfDisposedForCommentApi() => ThrowIfDisposed();

        internal P.CommentAuthor GetOrCreateClassicCommentAuthor(PowerPointCommentAuthor author) {
            ValidateClassicCommentAuthor(author);
            CommentAuthorsPart? part = SdkPresentationPart.CommentAuthorsPart;
            if (part == null) {
                part = SdkPresentationPart.AddNewPart<CommentAuthorsPart>();
                part.CommentAuthorList = new P.CommentAuthorList();
            }
            if (part.CommentAuthorList == null) part.CommentAuthorList = new P.CommentAuthorList();
            P.CommentAuthor? existing = part.CommentAuthorList.Elements<P.CommentAuthor>()
                .FirstOrDefault(candidate => string.Equals(candidate.Name?.Value, author.Name,
                    StringComparison.Ordinal) && string.Equals(candidate.Initials?.Value,
                    author.ClassicInitials, StringComparison.Ordinal));
            if (existing != null) return existing;
            uint id = AllocateClassicAuthorId(part.CommentAuthorList);
            var created = new P.CommentAuthor {
                Id = id,
                Name = author.Name,
                Initials = author.ClassicInitials,
                LastIndex = 0U,
                ColorIndex = id
            };
            part.CommentAuthorList.Append(created);
            return created;
        }

        internal uint AllocateClassicCommentIndex(P.CommentAuthor author) {
            uint? authorId = author.Id?.Value;
            var usedIndexes = new HashSet<uint>(LoadedSlides.SelectMany(slide =>
                    slide.SlidePart.SlideCommentsPart?.CommentList?
                        .Elements<P.Comment>() ?? Enumerable.Empty<P.Comment>())
                .Where(comment => comment.AuthorId?.Value == authorId)
                .Where(comment => comment.Index?.Value != null)
                .Select(comment => comment.Index!.Value));
            (uint next, uint last) = FindClassicCommentIndexes(usedIndexes, author.LastIndex?.Value);
            author.LastIndex = last;
            return next;
        }

        private static (uint Next, uint Last) FindClassicCommentIndexes(HashSet<uint> usedIndexes, uint? lastIndex) {
            const uint maximum = int.MaxValue;
            uint firstCandidate = lastIndex >= maximum ? 0U : (lastIndex ?? 0U) + 1U;
            uint next = FindAvailableUInt32Id(usedIndexes, firstCandidate, "classic-comment", maximum);
            return (next, usedIndexes.Count == 0 ? next : Math.Max(usedIndexes.Max(), next));
        }

        internal PowerPointCommentAuthor ResolveClassicCommentAuthor(uint? authorId) {
            P.CommentAuthor? author = SdkPresentationPart.CommentAuthorsPart?.CommentAuthorList?
                .Elements<P.CommentAuthor>()
                .FirstOrDefault(candidate => candidate.Id?.Value == authorId);
            return author == null
                ? new PowerPointCommentAuthor("Unknown")
                : PowerPointCommentAuthor.FromImportedClassic(
                    author.Name?.Value ?? "Unknown", author.Initials?.Value);
        }

        internal void RemoveClassicCommentAuthorIfUnused(uint? authorId) {
            if (!authorId.HasValue) return;
            CommentAuthorsPart? part = SdkPresentationPart.CommentAuthorsPart;
            P.CommentAuthor? author = part?.CommentAuthorList?
                .Elements<P.CommentAuthor>()
                .FirstOrDefault(candidate => candidate.Id?.Value == authorId.Value);
            uint[] survivingIndexes = LoadedSlides.SelectMany(slide =>
                    slide.SlidePart.SlideCommentsPart?.CommentList?
                        .Elements<P.Comment>() ?? Enumerable.Empty<P.Comment>())
                .Where(comment => comment.AuthorId?.Value == authorId.Value)
                .Select(comment => comment.Index?.Value ?? 0U)
                .ToArray();
            if (survivingIndexes.Length > 0) {
                if (author != null) author.LastIndex = survivingIndexes.Max();
                return;
            }
            author?.Remove();
            if (part?.CommentAuthorList == null
                || part.CommentAuthorList.Elements<P.CommentAuthor>().Any()) return;
            SdkPresentationPart.DeletePart(part);
        }

        internal void GetCommentAuthorIdsForSlideRemoval(
            PowerPointSlide slide, out uint[] classicAuthorIds,
            out string[] modernAuthorIds) {
            classicAuthorIds = slide.SlidePart.SlideCommentsPart?.CommentList?
                .Elements<P.Comment>()
                .Where(comment => comment.AuthorId?.Value != null)
                .Select(comment => comment.AuthorId!.Value)
                .Distinct()
                .ToArray() ?? Array.Empty<uint>();
            modernAuthorIds = slide.SlidePart.Parts
                .Select(pair => pair.OpenXmlPart)
                .OfType<PowerPointCommentPart>()
                .SelectMany(part => part.CommentList?.Elements<P188.Comment>()
                    ?? Enumerable.Empty<P188.Comment>())
                .SelectMany(comment => new[] { comment.AuthorId?.Value }
                    .Concat(comment.Descendants<P188.CommentReply>()
                        .Select(reply => reply.AuthorId?.Value)))
                .Where(authorId => !string.IsNullOrWhiteSpace(authorId))
                .Select(authorId => authorId!)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }

        internal void ReconcileCommentAuthorsAfterSlideRemoval(
            IEnumerable<uint> classicAuthorIds,
            IEnumerable<string> modernAuthorIds) {
            foreach (uint authorId in classicAuthorIds) {
                RemoveClassicCommentAuthorIfUnused(authorId);
            }
            foreach (string authorId in modernAuthorIds) {
                RemoveModernCommentAuthorIfUnused(authorId);
            }
        }

        internal static string CreateModernCommentId() =>
            Guid.NewGuid().ToString("B").ToUpperInvariant();

        internal static void ValidateCommentText(string text) {
            ArgumentException.ThrowIfNullOrWhiteSpace(text);
            if (text.Length > MaxModernCommentTextLength) {
                throw new ArgumentException(
                    $"Modern comment text cannot exceed {MaxModernCommentTextLength:N0} characters.",
                    nameof(text));
            }
            int paragraphCount = 1;
            for (int index = 0; index < text.Length; index++) {
                if (text[index] == '\r') {
                    if (index + 1 < text.Length && text[index + 1] == '\n') index++;
                    paragraphCount++;
                } else if (text[index] == '\n') {
                    paragraphCount++;
                }
                if (paragraphCount > MaxModernCommentParagraphCount) {
                    throw new ArgumentException(
                        $"Modern comment text cannot exceed {MaxModernCommentParagraphCount:N0} paragraphs.",
                        nameof(text));
                }
            }
            PowerPointXmlValueValidator.ValidateCharacters(text,
                nameof(text), "Comment text");
        }

        internal static void ValidateClassicCommentText(string text,
            string parameterName) {
            if (string.IsNullOrWhiteSpace(text)) {
                throw new ArgumentException("Comment text cannot be empty.",
                    parameterName);
            }
            if (text.Length > 32000) {
                throw new ArgumentException(
                    "Classic comment text cannot exceed 32,000 characters.",
                    parameterName);
            }
            if (text.IndexOf('\0') >= 0) {
                throw new ArgumentException(
                    "Classic comment text cannot contain a NUL character.",
                    parameterName);
            }
            PowerPointXmlValueValidator.ValidateCharacters(text,
                parameterName, "Classic comment text");
        }

        internal static void ValidateClassicCommentPosition(long value,
            string parameterName) {
            if (value < int.MinValue || value > int.MaxValue) {
                throw new ArgumentOutOfRangeException(parameterName,
                    "Classic comment positions must fit in the binary PowerPoint signed 32-bit coordinate range.");
            }
        }

        internal static void ValidateModernCommentPosition(long value,
            string parameterName) => PowerPointDrawingValueValidator
            .ValidateCoordinate(value, parameterName,
                "Modern comment positions");

        private static void ValidateClassicCommentAuthor(
            PowerPointCommentAuthor author) {
            ValidateCommentAuthorIdentity(author);
            if (author.Name.Length > 52
                || (author.ClassicInitials?.Length ?? 0) > 52) {
                throw new ArgumentException(
                    "Classic comment author names and initials cannot exceed 52 characters.",
                    nameof(author));
            }
            if (author.Name.IndexOf('\0') >= 0
                || (author.ClassicInitials?.IndexOf('\0') ?? -1) >= 0) {
                throw new ArgumentException(
                    "Classic comment author names and initials cannot contain a NUL character.",
                    nameof(author));
            }
        }

        private static void ValidateCommentAuthorIdentity(
            PowerPointCommentAuthor author) {
            ArgumentNullException.ThrowIfNull(author);
            PowerPointXmlValueValidator.ValidateCharacters(author.Name,
                nameof(author), "Author name");
            PowerPointXmlValueValidator.ValidateCharacters(author.Initials,
                nameof(author), "Author initials");
            if (author.UserId != null) {
                PowerPointXmlValueValidator.ValidateCharacters(author.UserId,
                    nameof(author), "Author user identifier");
            }
            if (author.ProviderId != null) {
                PowerPointXmlValueValidator.ValidateCharacters(author.ProviderId,
                    nameof(author), "Author provider identifier");
            }
        }

        private void EnsureCommentSlide(PowerPointSlide slide) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(slide);
            if (!Slides.Contains(slide)) {
                throw new ArgumentException("The slide does not belong to this presentation.", nameof(slide));
            }
        }

        internal void EnsureAttachedCommentSlide(PowerPointSlide slide) {
            if (!Slides.Contains(slide)) {
                throw new InvalidOperationException(
                    "The comment's slide is no longer attached to the presentation.");
            }
        }

        private static uint AllocateClassicAuthorId(P.CommentAuthorList authors) {
            var usedIds = new HashSet<uint>(authors.Elements<P.CommentAuthor>()
                .Where(author => author.Id?.Value != null)
                .Select(author => author.Id!.Value));
            return FindAvailableUInt32Id(usedIds, 0U,
                "classic-comment-author");
        }

    }
}
