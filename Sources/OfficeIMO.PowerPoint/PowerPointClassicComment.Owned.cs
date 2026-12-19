using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>Editable classic PowerPoint comment stored in a slide's review part.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointClassicComment {
        private const int PresentationNamespace = OfficeXmlNamespaces.PresentationML;

        private readonly PowerPointDocument _presentation;
        private readonly PowerPointSlide _slide;
        private readonly string _part;
        private readonly OfficeXmlNode _comment;

        internal PowerPointClassicComment(PowerPointDocument presentation, PowerPointSlide slide,
            string part, OfficeXmlNode comment) {
            _presentation = presentation;
            _slide = slide;
            _part = part;
            _comment = comment;
        }

        /// <summary>Per-author comment index stored by PowerPoint.</summary>
        public uint Index => ReadUInt("idx") ?? 0U;

        /// <summary>Comment author.</summary>
        public PowerPointCommentAuthor Author => _presentation.TryReadClassicCommentAuthor(ReadUInt("authorId"), out PowerPointCommentAuthor? author)
            ? author! : throw new InvalidDataException("The classic comment's author list could not be read.");

        /// <summary>Visible review text.</summary>
        public string Text {
            get {
                OfficeXmlNode comment = RequireAttached();
                if (_presentation.AssignedClassicCommentText(comment) is { } assigned) return assigned;
                OfficeXmlNode text = comment.Child(PresentationNamespace, "text");
                if (text.Tree is not { } tree) return string.Empty;
                int first = tree.FirstChildOf(text.Node);
                return first != OfficeXmlTree.NoNode && tree.KindOf(first) == OfficeXmlTreeNodeKind.Text
                    ? tree.GetText(first) : string.Empty;
            }
            set {
                PowerPointDocument.ValidateClassicCommentText(value, nameof(value));
                OfficeXmlNode comment = RequireEditable();
                OfficeXmlNode previous = comment.Child(PresentationNamespace, "text");
                OfficeXmlNode replacement = PowerPointDocument.CreateClassicCommentElement(comment, "text");
                _presentation.SetClassicCommentText(comment, replacement, value);
                comment.InsertBefore(replacement, previous.IsNone ? comment.Child(PresentationNamespace, "extLst") : previous);
                if (!previous.IsNone) previous.Remove();
                _presentation.MarkPackageEdited();
            }
        }

        /// <summary>Required creation timestamp.</summary>
        public DateTimeOffset? Created {
            get => _presentation.ReadClassicCommentCreated(RequireAttached());
            set {
                if (!value.HasValue) throw new ArgumentNullException(nameof(value), "Classic comments require a creation timestamp.");
                _presentation.SetClassicCommentCreated(RequireEditable(), value.Value);
                _presentation.MarkPackageEdited();
            }
        }

        /// <summary>Classic comment X position.</summary>
        public OfficeLength X {
            get => PowerPointDocument.ClassicCommentPositionToLength(ReadPosition("x"));
            set => WritePosition("x", value);
        }

        /// <summary>Classic comment Y position.</summary>
        public OfficeLength Y {
            get => PowerPointDocument.ClassicCommentPositionToLength(ReadPosition("y"));
            set => WritePosition("y", value);
        }

        /// <summary>Reassigns the comment to an existing or newly created author.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetAuthor(PowerPointCommentAuthor author) {
            ArgumentNullException.ThrowIfNull(author);
            if (!_presentation.TryReassignPackageClassicComment(_slide, _part, RequireEditable(), author))
                throw new InvalidDataException("The classic comment could not be reassigned safely.");
        }

        /// <summary>Removes this comment from its slide.</summary>
        public void Remove() {
            if (!_presentation.TryRemovePackageClassicComment(_slide, _part, RequireEditable()))
                throw new InvalidDataException("The classic comment could not be removed safely.");
        }

        private OfficeXmlNode RequireAttached() {
            _presentation.ThrowIfDisposedForCommentApi();
            if (_slide.RemovedFromPackage)
                throw new InvalidOperationException("The comment's slide is no longer attached to the presentation.");
            if (!_comment.IsAttached || _presentation.GetPackageXml(_part) != _comment.Tree)
                throw new InvalidOperationException("The classic comment is no longer attached to the presentation.");
            return _comment;
        }

        private OfficeXmlNode RequireEditable() {
            OfficeXmlNode comment = RequireAttached();
            OfficeOpcEditablePackage package = _presentation.EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            _presentation.ValidateClassicCommentMarkup(package, _part, comment.Parent);
            return comment;
        }

        private uint? ReadUInt(string attribute) {
            string? text = RequireAttached().Attribute(attribute);
            if (text == string.Empty) throw new InvalidOperationException("The classic comment's '" + attribute + "' attribute has no value.");
            return text == null ? null : XmlConvert.ToUInt32(text);
        }

        private long ReadPosition(string axis) {
            string? text = RequireAttached().Child(PresentationNamespace, "pos").Attribute(axis);
            if (text == string.Empty) throw new InvalidOperationException("The classic comment's '" + axis + "' coordinate has no value.");
            return text == null ? 0L : XmlConvert.ToInt64(text);
        }

        private void WritePosition(string axis, OfficeLength value) {
            long nativePosition = PowerPointDocument.LengthToClassicCommentPosition(value);
            PowerPointDocument.ValidateClassicCommentPosition(nativePosition, nameof(value));
            OfficeXmlNode comment = RequireEditable();
            OfficeXmlNode position = comment.Child(PresentationNamespace, "pos");
            if (position.IsNone) {
                OfficeXmlTree tree = comment.Tree!;
                var first = new OfficeXmlNode(tree, tree.FirstChildOf(comment.Node));
                position = comment.InsertBefore(PowerPointDocument.CreateClassicCommentElement(comment, "pos"), first);
                position.SetInt64Attribute("x", 0L);
                position.SetInt64Attribute("y", 0L);
            }
            position.SetInt64Attribute(axis, nativePosition);
            _presentation.MarkPackageEdited();
        }
    }
}
