using System.Xml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Editable modern threaded PowerPoint comment.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointModernComment {
        private readonly PowerPointModernReviewAnchor _anchor;

        internal PowerPointModernComment(PowerPointDocument document, PowerPointSlide slide, PowerPointPartRef part, OfficeXmlNode node) =>
            _anchor = new PowerPointModernReviewAnchor(document, slide, part, node);

        /// <summary>Stable modern comment identifier.</summary>
        public string Id => _anchor.Element.Attribute("id") ?? string.Empty;

        /// <summary>Comment author.</summary>
        public PowerPointCommentAuthor Author => _anchor.Author;

        /// <summary>Visible review text.</summary>
        /// <exception cref="NotSupportedException">The imported comment uses rich text markup that cannot be replaced without losing formatting.</exception>
        public string Text { get => _anchor.Text; set => _anchor.Text = value; }

        /// <summary>Review status.</summary>
        public PowerPointModernCommentStatus Status { get => _anchor.Status; set => _anchor.Status = value; }

        /// <summary>Creation timestamp.</summary>
        public DateTime? Created { get => _anchor.Created; set => _anchor.Created = value; }

        /// <summary>Comment X position within the DrawingML coordinate range.</summary>
        public OfficeLength X { get => GetPosition("x"); set => SetPosition("x", value); }

        /// <summary>Comment Y position within the DrawingML coordinate range.</summary>
        public OfficeLength Y { get => GetPosition("y"); set => SetPosition("y", value); }

        /// <summary>Replies in package order.</summary>
        public IReadOnlyList<PowerPointModernCommentReply> Replies =>
            PowerPointDocument.ModernReviewChildren(PowerPointDocument.ModernReviewChild(_anchor.Element, "replyLst"), "reply")
                .Select(reply => new PowerPointModernCommentReply(_anchor, reply)).ToArray();

        /// <summary>Adds a reply to this comment.</summary>
        public PowerPointModernCommentReply AddReply(PowerPointCommentAuthor author, string text,
            PowerPointModernCommentStatus status = PowerPointModernCommentStatus.Active, DateTime? created = null) {
            ArgumentNullException.ThrowIfNull(author);
            PowerPointDocument.ValidateCommentText(text);
            OfficeXmlNode comment = _anchor.Element;
            string token = PowerPointDocument.ModernStatusToken(status);
            string? authorId = _anchor.Document.GetOrCreateModernCommentAuthorId(author);
            OfficeXmlNode replies = PowerPointDocument.ModernReviewChild(comment, "replyLst");
            if (replies.IsNone) {
                OfficeXmlNode before = PowerPointDocument.ModernReviewChild(comment, "txBody");
                if (before.IsNone) before = PowerPointDocument.ModernReviewChild(comment, "extLst");
                replies = comment.InsertBefore(PowerPointDocument.CreateModernReviewElement(comment, "replyLst"), before);
            }
            OfficeXmlNode reply = PowerPointDocument.CreateModernReviewRecord(replies, "reply", authorId, token, created);
            PowerPointDocument.WriteNewModernCommentText(reply, text);
            reply = replies.InsertBefore(reply, PowerPointDocument.ModernReviewChild(replies, "extLst"));
            _anchor.Part.MarkEdited();
            return new PowerPointModernCommentReply(_anchor, reply);
        }

        /// <summary>Reassigns the comment to an existing or newly created author.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetAuthor(PowerPointCommentAuthor author) => _anchor.SetAuthor(author);

        /// <summary>Removes the comment and all of its replies.</summary>
        public void Remove() {
            OfficeXmlNode comment = _anchor.Element;
            OfficeXmlNode list = comment.Parent;
            bool last = PowerPointDocument.ModernReviewChildren(list, "cm").All(other => other == comment);
            if (last && (list.Attributes().Any(attribute => attribute.NamespaceUri != "http://www.w3.org/2000/xmlns/") ||
                list.FirstChild.Exists && list.Children().Count != 1 || list.Tree?.HasCommentsOrInstructions() == true)) {
                throw new NotSupportedException(
                    "The last modern comment cannot be removed while its comment part contains producer metadata that must be preserved.");
            }
            string?[] authors = PowerPointDocument.ModernReviewChildren(PowerPointDocument.ModernReviewChild(comment, "replyLst"), "reply")
                .Select(reply => reply.Attribute("authorId")).Concat(new[] { comment.Attribute("authorId") })
                .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            comment.RemoveKeepingLeadingMarkup();
            _anchor.Part.MarkEdited();
            if (last) {
                PowerPointPartRef slide = _anchor.Slide.PartRef;
                string? relationship = slide.RelationshipIdOf(_anchor.Part, PowerPointDocument.ModernReviewCommentsRelationship);
                PowerPointDocument.RemoveModernCommentRelationship(slide, _anchor.Part);
                if (relationship != null) slide.RemoveRelationshipIfUnused(relationship, slide, deleteDetachedGraph: true);
            }
            foreach (string? author in authors) _anchor.Document.RemoveModernCommentAuthorIfUnused(author);
        }

        private OfficeLength GetPosition(string dimension) =>
            OfficeLength.Emus(PowerPointDocument.ModernReviewChild(_anchor.Element, "pos").Int64Attribute(dimension) ?? 0L);

        private void SetPosition(string dimension, OfficeLength value) {
            long emus = value.ToEmus();
            PowerPointDocument.ValidateModernCommentPosition(emus, nameof(value));
            OfficeXmlNode comment = _anchor.Element;
            OfficeXmlNode position = PowerPointDocument.ModernReviewChild(comment, "pos");
            if (position.IsNone) {
                OfficeXmlNode before = PowerPointDocument.ModernReviewChild(comment, "replyLst");
                if (before.IsNone) before = PowerPointDocument.ModernReviewChild(comment, "txBody");
                if (before.IsNone) before = PowerPointDocument.ModernReviewChild(comment, "extLst");
                position = comment.InsertBefore(PowerPointDocument.CreateModernReviewElement(comment, "pos"), before);
                position.SetInt64Attribute("x", 0L);
                position.SetInt64Attribute("y", 0L);
            }
            position.SetInt64Attribute(dimension, emus);
            _anchor.Part.MarkEdited();
        }
    }

    /// <summary>Editable reply in a modern PowerPoint comment thread.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointModernCommentReply {
        private readonly PowerPointModernReviewAnchor _anchor;

        internal PowerPointModernCommentReply(PowerPointModernReviewAnchor comment, OfficeXmlNode node) =>
            _anchor = new PowerPointModernReviewAnchor(comment.Document, comment.Slide, comment.Part, node, comment);

        /// <summary>Stable reply identifier.</summary>
        public string Id => _anchor.Element.Attribute("id") ?? string.Empty;

        /// <summary>Reply author.</summary>
        public PowerPointCommentAuthor Author => _anchor.Author;

        /// <summary>Visible reply text.</summary>
        /// <exception cref="NotSupportedException">The imported reply uses rich text markup that cannot be replaced without losing formatting.</exception>
        public string Text { get => _anchor.Text; set => _anchor.Text = value; }

        /// <summary>Review status.</summary>
        public PowerPointModernCommentStatus Status { get => _anchor.Status; set => _anchor.Status = value; }

        /// <summary>Creation timestamp.</summary>
        public DateTime? Created { get => _anchor.Created; set => _anchor.Created = value; }

        /// <summary>Reassigns the reply to an existing or newly created author.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetAuthor(PowerPointCommentAuthor author) => _anchor.SetAuthor(author);

        /// <summary>Removes this reply from its thread.</summary>
        public void Remove() {
            OfficeXmlNode reply = _anchor.Element;
            string? author = reply.Attribute("authorId");
            OfficeXmlNode list = reply.Parent;
            reply.Remove();
            if (PowerPointDocument.IsEmptyReviewContainer(list)) list.Remove();
            _anchor.Part.MarkEdited();
            _anchor.Document.RemoveModernCommentAuthorIfUnused(author);
        }
    }

    /// <summary>Resolves a modern review item against the current part and checks that it still belongs to its thread.</summary>
    internal sealed class PowerPointModernReviewAnchor {
        private readonly PowerPointModernReviewAnchor? _comment;
        private readonly string? _id;
        private OfficeXmlNode _parent;
        private OfficeXmlNode _element;

        internal PowerPointModernReviewAnchor(PowerPointDocument document, PowerPointSlide slide, PowerPointPartRef part,
            OfficeXmlNode element, PowerPointModernReviewAnchor? comment = null) {
            Document = document;
            Slide = slide;
            Part = part;
            _comment = comment;
            _element = element;
            _parent = element.Parent;
            _id = element.Attribute("id");
        }

        internal PowerPointDocument Document { get; }
        internal PowerPointSlide Slide { get; }
        internal PowerPointPartRef Part { get; }

        internal OfficeXmlNode Element {
            get {
                Document.ThrowIfDisposedForCommentApi();
                Document.EnsureAttachedCommentSlide(Slide);
                OfficeXmlNode parent = _comment == null ? Part.Root : PowerPointDocument.ModernReviewChild(_comment.Element, "replyLst");
                if (parent.Exists && Slide.PartRef.RelationshipIdOf(Part, PowerPointDocument.ModernReviewCommentsRelationship) != null) {
                    if (parent != _parent && _id != null) {
                        string localName = _comment == null ? "cm" : "reply";
                        _element = PowerPointDocument.ModernReviewChildren(parent, localName)
                            .FirstOrDefault(candidate => candidate.Attribute("id") == _id);
                        _parent = parent;
                    }
                    if (_element.Exists && _element.Parent == parent) return _element;
                }
                throw new InvalidOperationException(_comment == null
                    ? "The modern comment is no longer attached to the presentation."
                    : "The modern comment reply is no longer attached to the presentation.");
            }
        }

        internal PowerPointCommentAuthor Author => Document.ResolveModernCommentAuthor(Element.Attribute("authorId"));

        internal string Text {
            get => PowerPointDocument.GetModernCommentText(Element);
            set {
                PowerPointDocument.ValidateCommentText(value);
                PowerPointDocument.SetModernCommentText(Element, value);
                Part.MarkEdited();
            }
        }

        internal PowerPointModernCommentStatus Status {
            get => PowerPointDocument.ParseModernStatus(Element.Attribute("status"));
            set {
                Element.SetAttribute("status", PowerPointDocument.ModernStatusToken(value));
                Part.MarkEdited();
            }
        }

        internal DateTime? Created {
            get => Element.Attribute("created") is { } token ? XmlConvert.ToDateTime(token, XmlDateTimeSerializationMode.RoundtripKind) : null;
            set {
                if (!value.HasValue) throw new ArgumentNullException(nameof(value), _comment == null
                    ? "Modern comments require a creation timestamp." : "Modern comment replies require a creation timestamp.");
                Element.SetAttribute("created", XmlConvert.ToString(value.Value, XmlDateTimeSerializationMode.RoundtripKind));
                Part.MarkEdited();
            }
        }

        internal void SetAuthor(PowerPointCommentAuthor author) {
            ArgumentNullException.ThrowIfNull(author);
            OfficeXmlNode node = Element;
            string? previous = node.Attribute("authorId");
            string? next = Document.GetOrCreateModernCommentAuthorId(author);
            if (string.Equals(previous, next, StringComparison.OrdinalIgnoreCase)) return;
            node.SetAttribute("authorId", next);
            Part.MarkEdited();
            Document.RemoveModernCommentAuthorIfUnused(previous);
        }
    }
}
