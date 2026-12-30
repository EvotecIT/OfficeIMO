using System.Collections.ObjectModel;
using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Comment technology represented by a review item.</summary>
    public enum PowerPointCommentKind {
        /// <summary>Classic PowerPoint comment.</summary>
        Classic,
        /// <summary>Modern threaded PowerPoint comment.</summary>
        Modern,
        /// <summary>Reply to a modern threaded comment.</summary>
        ModernReply
    }

    /// <summary>Read-only typed projection of a classic or modern PowerPoint comment.</summary>
    public sealed class PowerPointReviewComment {
        internal PowerPointReviewComment(PowerPointCommentKind kind, int slideNumber, string id,
            string? parentId, string? authorId, string? authorName, string text, DateTimeOffset? created,
            string? status, uint? shapeId, long? x, long? y) {
            Kind = kind;
            SlideNumber = slideNumber;
            Id = id;
            ParentId = parentId;
            AuthorId = authorId;
            AuthorName = authorName;
            Text = text;
            Created = created;
            Status = status;
            ShapeId = shapeId;
            X = x.HasValue ? (kind == PowerPointCommentKind.Classic
                ? PowerPointDocument.ClassicCommentPositionToLength(x.Value) : OfficeLength.Emus(x.Value)) : null;
            Y = y.HasValue ? (kind == PowerPointCommentKind.Classic
                ? PowerPointDocument.ClassicCommentPositionToLength(y.Value) : OfficeLength.Emus(y.Value)) : null;
        }

        /// <summary>Comment technology.</summary>
        public PowerPointCommentKind Kind { get; }
        /// <summary>1-based slide number.</summary>
        public int SlideNumber { get; }
        /// <summary>Stable comment identifier within its technology.</summary>
        public string Id { get; }
        /// <summary>Parent comment identifier for replies.</summary>
        public string? ParentId { get; }
        /// <summary>Author identifier.</summary>
        public string? AuthorId { get; }
        /// <summary>Resolved author display name.</summary>
        public string? AuthorName { get; }
        /// <summary>Visible comment text.</summary>
        public string Text { get; }
        /// <summary>Creation timestamp when present.</summary>
        public DateTimeOffset? Created { get; }
        /// <summary>Modern comment status when present.</summary>
        public string? Status { get; }
        /// <summary>Anchored shape identifier when present.</summary>
        public uint? ShapeId { get; }
        /// <summary>Classic comment X position when present.</summary>
        public OfficeLength? X { get; }
        /// <summary>Classic comment Y position when present.</summary>
        public OfficeLength? Y { get; }
    }

    /// <summary>Read-only review inspection across classic and modern PowerPoint comments.</summary>
    public sealed class PowerPointReviewReport {
        internal PowerPointReviewReport(IList<PowerPointReviewComment> comments) {
            Comments = new ReadOnlyCollection<PowerPointReviewComment>(
                new List<PowerPointReviewComment>(comments));
        }

        /// <summary>Report schema version.</summary>
        public int SchemaVersion => 1;
        /// <summary>Comments in slide and package order.</summary>
        public IReadOnlyList<PowerPointReviewComment> Comments { get; }
        /// <summary>Classic comment count.</summary>
        public int ClassicCount => Comments.Count(comment => comment.Kind == PowerPointCommentKind.Classic);
        /// <summary>Modern comment and reply count.</summary>
        public int ModernCount => Comments.Count(comment => comment.Kind != PowerPointCommentKind.Classic);
        /// <summary>Whether the deck contains review content.</summary>
        public bool HasComments => Comments.Count > 0;

        /// <summary>Serializes review metadata as deterministic JSON.</summary>
        public string ToJson() {
            var json = new StringBuilder();
            json.Append("{\"schemaVersion\":1,\"commentCount\":").Append(Comments.Count)
                .Append(",\"comments\":[");
            for (int index = 0; index < Comments.Count; index++) {
                PowerPointReviewComment comment = Comments[index];
                json.Append('{')
                    .Append("\"kind\":\"").Append(comment.Kind).Append("\",")
                    .Append("\"slideNumber\":").Append(comment.SlideNumber).Append(',')
                    .Append("\"id\":\"").Append(Escape(comment.Id)).Append("\",")
                    .Append("\"authorName\":").Append(JsonString(comment.AuthorName)).Append(',')
                    .Append("\"text\":\"").Append(Escape(comment.Text)).Append("\",")
                    .Append("\"status\":").Append(JsonString(comment.Status)).Append('}');
                if (index < Comments.Count - 1) json.Append(',');
            }
            return json.Append("]}").ToString();
        }

        private static string JsonString(string? value) => value == null ? "null" : "\"" + Escape(value) + "\"";
        private static string Escape(string value) => (value ?? string.Empty).Replace("\\", "\\\\")
            .Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
    }

    /// <summary>Detected animation/timing node kind.</summary>
    public enum PowerPointAnimationKind {
        /// <summary>Sequential timing container.</summary>
        Sequence,
        /// <summary>Parallel timing container.</summary>
        Parallel,
        /// <summary>Property animation.</summary>
        Animate,
        /// <summary>Color animation.</summary>
        AnimateColor,
        /// <summary>Visual effect animation.</summary>
        AnimateEffect,
        /// <summary>Motion path animation.</summary>
        AnimateMotion,
        /// <summary>Rotation animation.</summary>
        AnimateRotation,
        /// <summary>Scale animation.</summary>
        AnimateScale,
        /// <summary>Set-value timing action.</summary>
        Set,
        /// <summary>Command timing action.</summary>
        Command,
        /// <summary>Audio or video timing action.</summary>
        Media,
        /// <summary>Unclassified timing node.</summary>
        Other
    }

    /// <summary>Typed read-only projection of one animation/timing node.</summary>
    public sealed class PowerPointAnimationNode {
        internal PowerPointAnimationNode(int slideNumber, PowerPointAnimationKind kind, string elementName,
            string? timingId, uint? shapeId, string? shapeName, string? trigger, string? delay,
            string? duration, string? presetClass, string? presetId, string? presetSubtype) {
            SlideNumber = slideNumber;
            Kind = kind;
            ElementName = elementName;
            TimingId = timingId;
            ShapeId = shapeId;
            ShapeName = shapeName;
            Trigger = trigger;
            Delay = delay;
            Duration = duration;
            PresetClass = presetClass;
            PresetId = presetId;
            PresetSubtype = presetSubtype;
        }

        /// <summary>1-based slide number.</summary>
        public int SlideNumber { get; }
        /// <summary>Detected animation kind.</summary>
        public PowerPointAnimationKind Kind { get; }
        /// <summary>Original OOXML local element name.</summary>
        public string ElementName { get; }
        /// <summary>Common timing node identifier.</summary>
        public string? TimingId { get; }
        /// <summary>Target shape identifier.</summary>
        public uint? ShapeId { get; }
        /// <summary>Resolved target shape name.</summary>
        public string? ShapeName { get; }
        /// <summary>Detected trigger event.</summary>
        public string? Trigger { get; }
        /// <summary>Authored delay value.</summary>
        public string? Delay { get; }
        /// <summary>Authored duration value.</summary>
        public string? Duration { get; }
        /// <summary>PowerPoint preset class.</summary>
        public string? PresetClass { get; }
        /// <summary>PowerPoint preset identifier.</summary>
        public string? PresetId { get; }
        /// <summary>PowerPoint preset subtype.</summary>
        public string? PresetSubtype { get; }
    }

    /// <summary>Read-only animation inspection report.</summary>
    public sealed class PowerPointAnimationReport {
        internal PowerPointAnimationReport(IList<PowerPointAnimationNode> nodes) {
            Nodes = new ReadOnlyCollection<PowerPointAnimationNode>(
                new List<PowerPointAnimationNode>(nodes));
        }

        /// <summary>Report schema version.</summary>
        public int SchemaVersion => 1;
        /// <summary>Timing nodes in slide and tree order.</summary>
        public IReadOnlyList<PowerPointAnimationNode> Nodes { get; }
        /// <summary>Whether animation/timing markup was found.</summary>
        public bool HasAnimations => Nodes.Count > 0;
    }

    /// <summary>Safety limits for inspecting untrusted presentation timing trees.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointAnimationInspectionOptions {
        /// <summary>Maximum XML elements visited across all slide timing trees.</summary>
        public int MaxXmlElements { get; set; } = 100_000;
        /// <summary>Maximum timing-tree nesting depth visited.</summary>
        public int MaxXmlDepth { get; set; } = 128;
        /// <summary>Maximum animation nodes projected into the report.</summary>
        public int MaxAnimationNodes { get; set; } = 10_000;
        // The caller's token for one inspection; set on a private copy.
        internal CancellationToken CancellationToken { get; private set; }

        internal PowerPointAnimationInspectionOptions WithCancellation(CancellationToken cancellationToken) => new() {
            MaxXmlElements = MaxXmlElements,
            MaxXmlDepth = MaxXmlDepth,
            MaxAnimationNodes = MaxAnimationNodes,
            CancellationToken = cancellationToken
        };

        internal void Validate() {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxXmlElements);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxXmlDepth);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAnimationNodes);
        }
    }

    public sealed partial class PowerPointDocument {
        /// <summary>Inspects classic and modern comments without mutating review markup.</summary>
        /// <param name="cancellationToken">Checked between slides, comments and replies.</param>
        public PowerPointReviewReport InspectReviewComments(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ThrowIfDisposed();
            IReadOnlyList<PowerPointSlide> slides = ReadInspectionSlides();
            PowerPointPartRef presentation = ReadInspectionPresentationPart();
            var comments = new List<PowerPointReviewComment>();
            Dictionary<uint, string> classicAuthors = GetClassicAuthors(presentation);
            Dictionary<string, string> modernAuthors = GetModernAuthors(presentation);
            for (int index = 0; index < slides.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                PowerPointPartRef slide = slides[index].PartRef;
                AddClassicComments(slide, index + 1, classicAuthors, comments, cancellationToken);
                AddModernComments(slide, index + 1, modernAuthors, comments, cancellationToken);
            }
            return new PowerPointReviewReport(comments);
        }

        /// <summary>Inspects slide timing trees before any animation authoring is attempted.</summary>
        /// <param name="options">Traversal and result limits, or null for the defaults.</param>
        /// <param name="cancellationToken">Checked between slides and while timing trees are walked.</param>
        public PowerPointAnimationReport InspectAnimations(PowerPointAnimationInspectionOptions? options = null,
            CancellationToken cancellationToken = default) {
            ThrowIfDisposed();
            options = (options ?? new PowerPointAnimationInspectionOptions()).WithCancellation(cancellationToken);
            options.Validate();
            IReadOnlyList<PowerPointSlide> slides = ReadInspectionSlides();
            var nodes = new List<PowerPointAnimationNode>();
            int visitedElements = 0;
            for (int index = 0; index < slides.Count; index++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                PowerPointSlide slide = slides[index];
                OfficeXmlNode root = ReadInspectionRoot(slide.PartRef);
                OfficeXmlNode timing = root.Child(OfficeXmlNamespaces.PresentationML, "timing");
                if (timing.IsNone && root.Child(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent").IsNone) continue;
                var slideItems = new List<AnimationInspectionItem>();
                InspectAnimationTree(timing.Exists ? timing : root, timing.Exists, options, ref visitedElements, nodes.Count, slideItems);
                uint?[] shapeIds = slideItems
                    .Select(item => item.Target.UInt32Attribute("spid"))
                    .ToArray();
                Dictionary<uint, string?> shapeNames = ResolveAnimationShapeNames(slide, shapeIds);
                for (int itemIndex = 0; itemIndex < slideItems.Count; itemIndex++) {
                    AnimationInspectionItem item = slideItems[itemIndex];
                    uint? shapeId = shapeIds[itemIndex];
                    string? shapeName = shapeId.HasValue && shapeNames.TryGetValue(shapeId.Value, out string? resolvedName)
                        ? resolvedName
                        : null;
                    OfficeXmlNode preset = AnimationPresetNode(item.Common);
                    nodes.Add(new PowerPointAnimationNode(index + 1, MapAnimationKind(item.ElementName),
                        item.ElementName, ReadAnimationAttribute(item.Common, "id"), shapeId, shapeName,
                        ReadAnimationAttribute(item.Condition, "evt"), ReadAnimationAttribute(item.Condition, "delay"),
                        ReadAnimationAttribute(item.Common, "dur"), ReadAnimationAttribute(preset, "presetClass"),
                        ReadAnimationAttribute(preset, "presetID"), ReadAnimationAttribute(preset, "presetSubtype")));
                }
            }
            return new PowerPointAnimationReport(nodes);
        }

        // PowerPoint keeps an effect's preset on the timing node that groups its actions; older writers put it on the
        // action itself. An action may sit in a compatibility branch inside the effect's action list.
        private static OfficeXmlNode AnimationPresetNode(OfficeXmlNode actionTime) {
            if (actionTime.IsNone || actionTime.Attribute("presetClass") != null) return actionTime;
            OfficeXmlNode list = actionTime.Parent.Parent.Parent;
            while (list.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility) list = list.Parent;
            OfficeXmlNode owner = list.Is(OfficeXmlNamespaces.PresentationML, "childTnLst") ? list.Parent : default;
            return owner.Is(OfficeXmlNamespaces.PresentationML, "cTn") && owner.Attribute("presetClass") != null ? owner : actionTime;
        }

        private static Dictionary<uint, string?> ResolveAnimationShapeNames(
            PowerPointSlide slide,
            IEnumerable<uint?> shapeIds) {
            var unresolvedShapeIds = new HashSet<uint>(shapeIds.Where(shapeId => shapeId.HasValue)
                .Select(shapeId => shapeId!.Value));
            var shapeNames = new Dictionary<uint, string?>();
            if (unresolvedShapeIds.Count == 0) return shapeNames;

            foreach (PowerPointShape shape in slide
                         .EnumerateShapesDeep(slide.Shapes.Concat(slide.GetInheritedShapesForExport()), false, int.MaxValue, 128)) {
                if (!shape.Id.HasValue || !unresolvedShapeIds.Remove(shape.Id.Value)) continue;
                shapeNames.Add(shape.Id.Value, shape.Name);
                if (unresolvedShapeIds.Count == 0) break;
            }
            return shapeNames;
        }

        private IReadOnlyList<PowerPointSlide> ReadInspectionSlides() =>
            GetPackageSlides()
                ?? throw new InvalidDataException("The presentation slide list could not be read.");

        private PowerPointPartRef ReadInspectionPresentationPart() {
            if (ReadablePackage is { } package &&
                FirstRelated(package, null, OfficeOpcPackage.OfficeDocumentRelationshipType, out _) is { } part) {
                return PowerPointPartRef.Package(this, part);
            }
            throw new InvalidDataException("The presentation part could not be read.");
        }

        private static OfficeXmlNode ReadInspectionRoot(PowerPointPartRef part) {
            if (part.IsNone) return default;
            if (part.Document?.GetPackageXml(part.Name) is { } tree) return new OfficeXmlNode(tree, tree.Root);
            throw new InvalidDataException("The presentation part could not be read: " + part.Name);
        }

        private static void InspectAnimationTree(OfficeXmlNode start, bool startInTiming, PowerPointAnimationInspectionOptions options,
            ref int visitedElements, int existingAnimationCount, IList<AnimationInspectionItem> destination) {
            const int presentation = OfficeXmlNamespaces.PresentationML;
            var stack = new Stack<AnimationInspectionFrame>();
            int scheduledElements = visitedElements;
            ScheduleAnimationChildren(start, 1, null, startInTiming, options, stack, ref scheduledElements);
            while (stack.Count > 0) {
                (OfficeXmlNode element, int depth, AnimationInspectionItem? owner, bool inTiming) = stack.Pop();
                if ((visitedElements++ & 0xFF) == 0) options.CancellationToken.ThrowIfCancellationRequested();
                if (depth > options.MaxXmlDepth) throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxXmlDepth", options.MaxXmlDepth, message: "Animation inspection exceeded MaxXmlDepth.");

                AnimationInspectionItem? childOwner = owner;
                if (inTiming && element.NamespaceId == presentation && MapAnimationKind(element.LocalName) != PowerPointAnimationKind.Other) {
                    if (existingAnimationCount + destination.Count >= options.MaxAnimationNodes) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxAnimationNodes", options.MaxAnimationNodes, message: "Animation inspection exceeded MaxAnimationNodes.");
                    }
                    childOwner = new AnimationInspectionItem(element.LocalName);
                    destination.Add(childOwner);
                } else if (owner != null) {
                    if (owner.Common.IsNone && element.Is(presentation, "cTn")) owner.Common = element;
                    else if (owner.Target.IsNone && element.Is(presentation, "spTgt")) owner.Target = element;
                    else if (owner.Condition.IsNone && element.Is(presentation, "cond")) owner.Condition = element;
                }

                ScheduleAnimationChildren(element, depth + 1, childOwner, inTiming || element.Is(presentation, "timing"),
                    options, stack, ref scheduledElements);
            }
        }

        private static void ScheduleAnimationChildren(OfficeXmlNode parent, int depth, AnimationInspectionItem? owner,
            bool inTiming, PowerPointAnimationInspectionOptions options, Stack<AnimationInspectionFrame> stack, ref int scheduled) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            if (parent.Is(mc, "AlternateContent")) {
                OfficeXmlNode branch = PowerPointMarkupCompatibility.SelectBranch(parent, OfficeOpenXmlFileFormatVersion.Microsoft365);
                if (branch.Exists) ScheduleAnimationElement(branch, depth, owner, inTiming, options, stack, ref scheduled);
                return;
            }
            for (OfficeXmlNode child = parent.LastChild; child.Exists; child = child.PreviousSibling) {
                if ((scheduled & 0xFF) == 0) options.CancellationToken.ThrowIfCancellationRequested();
                if (child.LocalName == "extLst" || !inTiming && !child.Is(OfficeXmlNamespaces.PresentationML, "timing") &&
                    !child.Is(mc, "AlternateContent")) continue;
                ScheduleAnimationElement(child, depth, owner, inTiming, options, stack, ref scheduled);
            }
        }

        private static void ScheduleAnimationElement(OfficeXmlNode element, int depth, AnimationInspectionItem? owner,
            bool inTiming, PowerPointAnimationInspectionOptions options, Stack<AnimationInspectionFrame> stack, ref int scheduled) {
            if (scheduled >= options.MaxXmlElements)
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxXmlElements", options.MaxXmlElements, message: "Animation inspection exceeded MaxXmlElements.");
            stack.Push(new AnimationInspectionFrame(element, depth, owner, inTiming));
            scheduled++;
        }

        private readonly record struct AnimationInspectionFrame(
            OfficeXmlNode Element, int Depth, AnimationInspectionItem? Owner, bool InTiming);

        private sealed class AnimationInspectionItem(string elementName) {
            internal string ElementName { get; } = elementName;
            internal OfficeXmlNode Common { get; set; }
            internal OfficeXmlNode Target { get; set; }
            internal OfficeXmlNode Condition { get; set; }
        }

        private const string ModernReviewNamespace = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
        private const string ModernReviewAuthorsRelationship = "http://schemas.microsoft.com/office/2018/10/relationships/authors";
        internal const string ModernReviewCommentsRelationship = "http://schemas.microsoft.com/office/2018/10/relationships/comments";

        private static Dictionary<uint, string> GetClassicAuthors(PowerPointPartRef presentation) {
            const int p = OfficeXmlNamespaces.PresentationML;
            var result = new Dictionary<uint, string>();
            OfficeXmlNode list = ReadInspectionRoot(presentation.RelatedPart(ClassicAuthorsRelationship));
            if (!list.Is(p, "cmAuthorLst")) return result;
            foreach (OfficeXmlNode author in list.Children(p, "cmAuthor")) {
                if (author.UInt32Attribute("id") is uint id) result[id] = author.Attribute("name") ?? string.Empty;
            }
            return result;
        }

        private static Dictionary<string, string> GetModernAuthors(PowerPointPartRef presentation) {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (PowerPointPartRef part in presentation.RelatedParts(ModernReviewAuthorsRelationship)) {
                OfficeXmlNode list = ReadInspectionRoot(part);
                if (!list.Is(ModernReviewNamespace, "authorLst")) continue;
                foreach (OfficeXmlNode author in list.Children()) {
                    if (!author.Is(ModernReviewNamespace, "author")) continue;
                    string? id = author.Attribute("id");
                    if (!string.IsNullOrWhiteSpace(id)) result[id!] = author.Attribute("name") ?? string.Empty;
                }
            }
            return result;
        }

        private static void AddClassicComments(PowerPointPartRef slide, int slideNumber,
            IDictionary<uint, string> authors, IList<PowerPointReviewComment> destination, CancellationToken cancellationToken) {
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode list = ReadInspectionRoot(slide.RelatedPart(ClassicCommentsRelationship));
            if (!list.Is(p, "cmLst")) return;
            foreach (OfficeXmlNode comment in list.Children(p, "cm")) {
                cancellationToken.ThrowIfCancellationRequested();
                uint? authorId = comment.UInt32Attribute("authorId");
                OfficeXmlNode position = comment.Child(p, "pos");
                OfficeXmlNode text = comment.Child(p, "text");
                destination.Add(new PowerPointReviewComment(PowerPointCommentKind.Classic, slideNumber,
                    (comment.UInt32Attribute("idx") ?? 0U).ToString(CultureInfo.InvariantCulture), null,
                    authorId?.ToString(CultureInfo.InvariantCulture),
                    authorId.HasValue && authors.TryGetValue(authorId.Value, out string? author) ? author : null,
                    text.IsNone ? comment.InnerText : text.InnerText, ReadReviewDate(comment, "dt"),
                    null, null, position.Int64Attribute("x"), position.Int64Attribute("y")));
            }
        }

        private static void AddModernComments(PowerPointPartRef slide, int slideNumber,
            IDictionary<string, string> authors, IList<PowerPointReviewComment> destination, CancellationToken cancellationToken) {
            foreach (PowerPointPartRef part in slide.RelatedParts(ModernReviewCommentsRelationship)) {
                OfficeXmlNode list = ReadInspectionRoot(part);
                if (!list.Is(ModernReviewNamespace, "cmLst")) continue;
                foreach (OfficeXmlNode comment in list.Children()) {
                    if (!comment.Is(ModernReviewNamespace, "cm")) continue;
                    cancellationToken.ThrowIfCancellationRequested();
                    string id = comment.Attribute("id") ?? "modern-" + slideNumber + "-" + destination.Count;
                    destination.Add(CreateModernComment(PowerPointCommentKind.Modern, slideNumber, id, null,
                        authors, comment, cancellationToken));
                    foreach (OfficeXmlNode reply in comment.Child(ModernReviewNamespace, "replyLst").Children()) {
                        if (!reply.Is(ModernReviewNamespace, "reply")) continue;
                        cancellationToken.ThrowIfCancellationRequested();
                        string replyId = reply.Attribute("id") ?? "modern-reply-" + slideNumber + "-" + destination.Count;
                        destination.Add(CreateModernComment(PowerPointCommentKind.ModernReply, slideNumber, replyId, id,
                            authors, reply, cancellationToken));
                    }
                }
            }
        }

        private static PowerPointReviewComment CreateModernComment(PowerPointCommentKind kind, int slideNumber,
            string id, string? parentId, IDictionary<string, string> authors, OfficeXmlNode element,
            CancellationToken cancellationToken) {
            string? authorId = element.Attribute("authorId");
            string? status = element.Attribute("status");
            if (string.IsNullOrWhiteSpace(status)) {
                OfficeXmlNode statusElement = element.Child(ModernReviewNamespace, "status");
                status = statusElement.Exists ? statusElement.InnerText : null;
            }

            var text = new StringBuilder();
            uint? shapeId = null;
            int visited = 0;
            OfficeXmlNode node = element.FirstChild;
            OfficeXmlNode reply = default;
            while (node.Exists) {
                if ((visited++ & 0xFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                bool extension = node.LocalName == "extLst";
                if (!extension) {
                    if (reply.IsNone && node.Is(ModernReviewNamespace, "reply")) reply = node;
                    if (reply.IsNone && node.Is(OfficeXmlNamespaces.DrawingML, "t")) text.Append(node.InnerText);
                    if (!shapeId.HasValue) {
                        foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                            if (attribute.LocalName is "spid" or "shapeId" &&
                                uint.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint parsed)) {
                                shapeId = parsed;
                                break;
                            }
                        }
                    }
                }

                if (!extension && node.FirstChild is { Exists: true } firstChild) {
                    node = firstChild;
                    continue;
                }
                while (node.Exists && node != element) {
                    if (node == reply) reply = default;
                    if (node.NextSibling is { Exists: true } sibling) {
                        node = sibling;
                        break;
                    }
                    node = node.Parent;
                }
                if (node == element) break;
            }
            return new PowerPointReviewComment(kind, slideNumber, id, parentId, authorId,
                authorId != null && authors.TryGetValue(authorId, out string? author) ? author : null,
                text.ToString(), ReadReviewDate(element, "created"), status, shapeId, null, null);
        }

        private static DateTimeOffset? ReadReviewDate(OfficeXmlNode node, string attribute) =>
            OfficeIMO.Core.Internal.OfficeTimestamp.Parse(node.Attribute(attribute));

        internal static PowerPointAnimationKind MapAnimationKind(string localName) {
            switch (localName) {
                case "seq": return PowerPointAnimationKind.Sequence;
                case "par": return PowerPointAnimationKind.Parallel;
                case "anim": return PowerPointAnimationKind.Animate;
                case "animClr": return PowerPointAnimationKind.AnimateColor;
                case "animEffect": return PowerPointAnimationKind.AnimateEffect;
                case "animMotion": return PowerPointAnimationKind.AnimateMotion;
                case "animRot": return PowerPointAnimationKind.AnimateRotation;
                case "animScale": return PowerPointAnimationKind.AnimateScale;
                case "set": return PowerPointAnimationKind.Set;
                case "cmd": return PowerPointAnimationKind.Command;
                case "audio": case "video": return PowerPointAnimationKind.Media;
                default: return PowerPointAnimationKind.Other;
            }
        }

        private static string? ReadAnimationAttribute(OfficeXmlNode element, string name) {
            string? value = element.Attribute(name);
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }
    }
}
