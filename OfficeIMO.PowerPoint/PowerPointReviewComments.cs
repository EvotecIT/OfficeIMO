using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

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

    public sealed partial class PowerPointDocument {
        private const int MaxModernCommentTextLength = 32000;
        private const int MaxModernCommentParagraphCount = 1024;
        /// <summary>Returns editable classic comments for a slide.</summary>
        public IReadOnlyList<PowerPointClassicComment> GetClassicComments(PowerPointSlide slide) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(slide);
            return TryReadClassicComments(slide)
                ?? throw new InvalidDataException("The slide's classic comments could not be read.");
        }

        /// <summary>Adds a classic comment that can round-trip through PPTX and binary PPT.</summary>
        public PowerPointClassicComment AddClassicComment(PowerPointSlide slide,
            PowerPointCommentAuthor author, string text, OfficeLength x = default, OfficeLength y = default,
            DateTime? created = null) {
            OfficeOpcEditablePackage package = GetEditableClassicCommentPackage(slide)
                ?? throw new InvalidOperationException("The slide is not in an editable presentation.");
            ArgumentNullException.ThrowIfNull(author);
            ValidateClassicCommentText(text, nameof(text));
            long nativeX = LengthToClassicCommentPosition(x);
            long nativeY = LengthToClassicCommentPosition(y);
            ValidateClassicCommentPosition(nativeX, nameof(x));
            ValidateClassicCommentPosition(nativeY, nameof(y));
            return TryAddPackageClassicComment(package, slide, author, text, nativeX, nativeY, created)
                ?? throw new InvalidDataException("The classic comment could not be added safely.");
        }

        private PowerPointPartRef EnsureModernCommentPart(PowerPointSlide slide, PowerPointPartRef current) {
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The slide is not in an editable presentation.");
            if (!current.IsNone) throw new InvalidDataException("The comment part has no readable comment list.");
            return CreateModernReviewPart(package, slide.PartRef, ModernReviewCommentsRelationship,
                ModernCommentContentType, "comments/modernComment.xml", "cmLst");
        }

        private PowerPointPartRef EnsureModernAuthorPart(PowerPointPartRef current) {
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            if (!current.IsNone) throw new InvalidDataException("The review part has no readable author list.");
            return CreateModernReviewPart(package, PresentationPartRef, ModernReviewAuthorsRelationship,
                ModernAuthorsContentType, "authors.xml", "authorLst");
        }

        internal void ThrowIfDisposedForCommentApi() => ThrowIfDisposed();

        private static (uint Next, uint Last) FindClassicCommentIndexes(HashSet<uint> usedIndexes, uint? lastIndex) {
            const uint maximum = int.MaxValue;
            uint firstCandidate = lastIndex >= maximum ? 0U : (lastIndex ?? 0U) + 1U;
            uint next = FindAvailableUInt32Id(usedIndexes, firstCandidate, "classic-comment", maximum);
            return (next, usedIndexes.Count == 0 ? next : Math.Max(usedIndexes.Max(), next));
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
    }
}
