using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        private static readonly XNamespace OfficeImoCommentNamespace =
            "https://officeimo.com/visio/comments/2026";
        internal const long MaxCommentsPartBytes = 12_000_000;
        internal const long MaxCommentsXmlCharacters = 10_000_000;
        internal const int MaxLoadedComments = 10_000;
        internal const int MaxCommentTextCharacters = 32_768;

        private static readonly XmlReaderSettings CommentsXmlReaderSettings = new() {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxCommentsXmlCharacters,
            MaxCharactersFromEntities = 0,
        };

        private static void LoadComments(VisioPackage package, VisioPackagePart documentPart, VisioDocument document, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeOpcRelationship? commentsRel = documentPart.GetRelationships(CommentsRelationshipType).FirstOrDefault();
            if (commentsRel == null) {
                return;
            }

            string commentsName = VisioPackage.GetTargetName(commentsRel);
            if (!package.PartExists(commentsName)) {
                return;
            }

            VisioPackagePart commentsPart = package.GetPart(commentsName);
            XDocument commentsXml = LoadCommentsXml(commentsPart, cancellationToken);
            XElement? root = commentsXml.Root;
            if (root == null) {
                return;
            }

            Dictionary<int, (string? Name, string? Initials, string? ResolutionId)> authors = new();
            XElement? authorList = root.Elements().FirstOrDefault(element => IsVisioElement(element, "AuthorList"));
            foreach (XElement authorElement in authorList?.Elements().Where(element => IsVisioElement(element, "AuthorEntry")) ?? Enumerable.Empty<XElement>()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!TryParseIntAttribute(authorElement, "ID", out int authorId)) {
                    continue;
                }

                authors[authorId] = (
                    authorElement.Attribute("Name")?.Value,
                    authorElement.Attribute("Initials")?.Value,
                    authorElement.Attribute("ResolutionID")?.Value);
            }

            XElement? commentList = root.Elements().FirstOrDefault(element => IsVisioElement(element, "CommentList"));
            int loadedCommentCount = 0;
            foreach (XElement commentElement in commentList?.Elements().Where(element => IsVisioElement(element, "CommentEntry")) ?? Enumerable.Empty<XElement>()) {
                cancellationToken.ThrowIfCancellationRequested();
                loadedCommentCount++;
                if (loadedCommentCount > MaxLoadedComments) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, nameof(MaxLoadedComments), MaxLoadedComments, loadedCommentCount,
                        $"Visio comments part contains more than {MaxLoadedComments} comments.");
                }

                string commentText = GetBoundedCommentText(commentElement);
                if (!TryParseIntAttribute(commentElement, "PageID", out int pageId)) {
                    continue;
                }

                VisioPage? page = document.Pages.FirstOrDefault(candidate => candidate.Id == pageId);
                if (page == null) {
                    continue;
                }

                TryParseIntAttribute(commentElement, "IX", out int commentId);
                TryParseIntAttribute(commentElement, "AuthorID", out int authorId);
                authors.TryGetValue(authorId, out var author);
                VisioComment comment = new(commentText) {
                    Id = commentId > 0 ? commentId : GetNextLoadedCommentId(page),
                    AuthorName = author.Name,
                    AuthorInitials = author.Initials,
                    AuthorResolutionId = author.ResolutionId,
                    ShapeId = ResolveCommentShapeId(page, commentElement.Attribute("ShapeID")?.Value),
                    CreatedAt = ParseCommentDate(commentElement.Attribute("Date")?.Value),
                    Done = ParseCommentBool(commentElement.Attribute("Done")?.Value),
                    AutoCommentType = TryParseIntAttribute(commentElement, "AutoCommentType", out int autoCommentType) ? autoCommentType : (int?)null
                };
                comment.ThreadId = (string?)commentElement.Attribute(
                    OfficeImoCommentNamespace + "threadId");
                if (int.TryParse((string?)commentElement.Attribute(
                        OfficeImoCommentNamespace + "parentId"),
                        NumberStyles.Integer, CultureInfo.InvariantCulture,
                        out int parentId) && parentId > 0) {
                    comment.ParentCommentId = parentId;
                }

                string? editDate = commentElement.Attribute("EditDate")?.Value;
                if (!string.IsNullOrWhiteSpace(editDate)) {
                    comment.EditedAt = ParseCommentDate(editDate);
                }

                page.CommentList.Add(comment);
            }
        }

        private static XDocument LoadCommentsXml(VisioPackagePart commentsPart, CancellationToken cancellationToken) {
            using Stream commentsStream = commentsPart.OpenRead();
            using Stream boundedStream = new BoundedReadStream(commentsStream, MaxCommentsPartBytes, nameof(MaxCommentsPartBytes), "Visio comments part");
            using XmlReader reader = XmlReader.Create(boundedStream, CommentsXmlReaderSettings);
            using var cancellable = new OfficeXmlLimitingReader(reader, "Visio comments XML",
                int.MaxValue, int.MaxValue, int.MaxValue, cancellationToken);
            try {
                return XDocument.Load(cancellable);
            } catch (XmlException exception) when (OfficeInvalidFile.IsXmlCharacterLimit(exception)) {
                throw XmlCharacterLimit(nameof(MaxCommentsXmlCharacters), MaxCommentsXmlCharacters, exception);
            }
        }

        private static string GetBoundedCommentText(XElement commentElement) {
            int textLength = 0;
            foreach (XText text in commentElement.DescendantNodes().OfType<XText>()) {
                textLength += text.Value.Length;
                if (textLength > MaxCommentTextCharacters) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, nameof(MaxCommentTextCharacters), MaxCommentTextCharacters, textLength,
                        $"Visio comment text exceeds {MaxCommentTextCharacters} characters.");
                }
            }

            return commentElement.Value;
        }

        private static bool IsVisioElement(XElement element, string localName) {
            return string.Equals(element.Name.LocalName, localName, StringComparison.OrdinalIgnoreCase);
        }

        private static bool TryParseIntAttribute(XElement element, string attributeName, out int value) {
            return int.TryParse(element.Attribute(attributeName)?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        private static int GetNextLoadedCommentId(VisioPage page) {
            int nextId = 1;
            HashSet<int> usedIds = new(page.Comments.Select(comment => comment.Id));
            while (usedIds.Contains(nextId)) {
                nextId++;
            }

            return nextId;
        }

        private static DateTimeOffset ParseCommentDate(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return DateTimeOffset.UtcNow;
            }

            try {
                DateTime parsed = XmlConvert.ToDateTime(value, XmlDateTimeSerializationMode.RoundtripKind);
                return new DateTimeOffset(parsed.ToUniversalTime());
            } catch (FormatException) {
                if (DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTimeOffset fallback)) {
                    return fallback;
                }

                return DateTimeOffset.UtcNow;
            }
        }

        private static bool ParseCommentBool(string? value) {
            return string.Equals(value, "1", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static string? ResolveCommentShapeId(VisioPage page, string? persistedId) {
            if (string.IsNullOrWhiteSpace(persistedId)) {
                return null;
            }

            foreach (VisioShape shape in page.AllShapes()) {
                if (string.Equals(shape.PersistedId, persistedId, StringComparison.Ordinal) ||
                    string.Equals(shape.Id, persistedId, StringComparison.Ordinal)) {
                    return shape.Id;
                }
            }

            foreach (VisioConnector connector in page.Connectors) {
                if (string.Equals(connector.PersistedId, persistedId, StringComparison.Ordinal) ||
                    string.Equals(connector.Id, persistedId, StringComparison.Ordinal)) {
                    return connector.Id;
                }
            }

            return persistedId;
        }

        private sealed class BoundedReadStream : Stream {
            private readonly Stream _inner;
            private readonly long _maxBytes;
            private readonly string _limitName;
            private readonly string _description;
            private long _bytesRead;

            internal BoundedReadStream(Stream inner, long maxBytes, string limitName, string description) {
                _inner = inner ?? throw new ArgumentNullException(nameof(inner));
                _maxBytes = maxBytes;
                _limitName = limitName;
                _description = string.IsNullOrWhiteSpace(description) ? "Stream" : description;
            }

            public override bool CanRead => _inner.CanRead;

            public override bool CanSeek => false;

            public override bool CanWrite => false;

            public override long Length => throw new NotSupportedException();

            public override long Position {
                get => _bytesRead;
                set => throw new NotSupportedException();
            }

            public override void Flush() {
                _inner.Flush();
            }

            public override int Read(byte[] buffer, int offset, int count) {
                int read = _inner.Read(buffer, offset, count);
                _bytesRead += read;
                if (_bytesRead > _maxBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Visio, _limitName, _maxBytes, _bytesRead,
                        $"{_description} exceeds {_maxBytes} bytes.");
                }

                return read;
            }

            public override long Seek(long offset, SeekOrigin origin) {
                throw new NotSupportedException();
            }

            public override void SetLength(long value) {
                throw new NotSupportedException();
            }

            public override void Write(byte[] buffer, int offset, int count) {
                throw new NotSupportedException();
            }
        }
    }
}
