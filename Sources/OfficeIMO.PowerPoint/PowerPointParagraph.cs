using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Represents a paragraph within a textbox.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class PowerPointParagraph : IPackageElementLifetime {
        private OfficeXmlNode _element;
        private readonly PowerPointPartRef _initialSlidePart;
        private readonly PowerPointPartRef _initialOwnerPart;
        private PowerPointSlide? _packageSlide;
        // The slide whose part (its own or its notes) holds the paragraph, when known: once removed, nothing binds.
        private readonly PowerPointSlide? _owningSlide;
        // Whether the element was removed before the package that held it went.
        private bool _removed;
        private PowerPointPartRef _packagePart;

        /// <summary>
        /// A paragraph (<c>a:p</c>) of a part, wherever the part is held. <paramref name="slidePart"/> is the slide the
        /// text belongs to and <paramref name="ownerPart"/> the part that holds it.
        /// </summary>
        internal PowerPointParagraph(OfficeXmlNode paragraph, PowerPointPartRef slidePart, PowerPointPartRef ownerPart, PowerPointSlide? owningSlide = null) {
            _element = paragraph;
            _owningSlide = owningSlide;
            _initialSlidePart = !slidePart.IsNone ? slidePart : ownerPart.Kind == PowerPointPartKind.Slide ? ownerPart : default;
            _initialOwnerPart = !ownerPart.IsNone ? ownerPart : slidePart;
            if (paragraph.Tree != null && !_initialOwnerPart.IsNone) {
                _packagePart = _initialOwnerPart;
                _initialOwnerPart.Document?.RegisterPackageElement(this);
            }
        }

        internal PowerPointParagraph(PowerPointSlide slide, OfficeXmlTree tree, int node) {
            _packageSlide = slide;
            _packagePart = _initialSlidePart = _initialOwnerPart = slide.PartRef;
            _element = new OfficeXmlNode(tree, node);
            slide.OwnerDocument?.RegisterPackageElement(this);
        }

        internal OfficeXmlNode Element {
            get {
                ResolveLayoutMove();
                ThrowIfRemoved();
                return _element;
            }
        }

        /// <summary>The paragraph's package tree while it works on one, or null.</summary>
        internal OfficeXmlTree? PackageTree => Element.Tree;

        /// <summary>The paragraph's node in <see cref="PackageTree"/>.</summary>
        internal int PackageNode => Element.Node;

        private void ResolveLayoutMove() {
            if (_element.Tree == null || _packagePart.Document is not { } document ||
                !document.TryResolveLayoutNodeMove(_element, out OfficeXmlNode element, out PowerPointSlide? slide) || slide == null) return;
            _element = element;
            _packageSlide = slide;
            _packagePart = slide.PartRef;
        }

        void IPackageElementLifetime.InvalidateRemoved() {
            ResolveLayoutMove();
            PowerPointSlide? owner = _packageSlide ?? _owningSlide;
            if (!_removed && OwnerSlideRemoved &&
                (owner?.RetainsClearedPackageContent != true || !owner.IsInDetachedPackageShape(_element))) _removed = true;
        }

        private void ThrowIfRemoved() {
            if (_removed) throw new InvalidOperationException("The content was removed from the presentation.");
        }

        // Whether the slide whose part holds the paragraph was removed; its part name can be reused by another slide.
        private bool OwnerSlideRemoved => (_packageSlide ?? _owningSlide) is { RemovedFromPackage: true };

        /// <summary>The slide the paragraph is on, found from where the element is now when it can be.</summary>
        internal PowerPointPartRef SlidePartRef {
            get {
                ResolveLayoutMove();
                ThrowIfRemoved();
                return OwnerSlideRemoved ? default : _packageSlide?.PartRef ?? _initialSlidePart;
            }
        }

        /// <summary>The part that holds the paragraph, found from where the element is now when it can be.</summary>
        internal PowerPointPartRef OwnerPartRef {
            get {
                ResolveLayoutMove();
                ThrowIfRemoved();
                if (OwnerSlideRemoved) return default;
                return !_packagePart.IsNone ? _packagePart : _initialOwnerPart;
            }
        }

        private void MarkEdited() => OwnerPartRef.MarkEdited();

        // A run wrapper for a child of this paragraph, bound the same way the paragraph is.
        // A node taken from the package tree binds by its place there.
        private PowerPointTextRun RunFor(OfficeXmlNode element) =>
            _packageSlide != null && element.Tree != null
                ? new PowerPointTextRun(_packageSlide, element.Tree, element.Node)
                : new PowerPointTextRun(element, SlidePartRef, OwnerPartRef, owningSlide: _owningSlide);

        /// <summary>
        /// Text content of the paragraph.
        /// </summary>
        public string Text {
            get => ReadText(Element);
            set {
                ClearInlineContent();
                InsertRun(value ?? string.Empty);
            }
        }

        /// <summary>Reads the same text as <see cref="InlineNodes" /> without creating run wrappers.</summary>
        internal static string ReadText(OfficeXmlNode paragraph) {
            string? single = null;
            System.Text.StringBuilder? builder = null;
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (child.NamespaceId != OfficeXmlNamespaces.DrawingML) continue;
                string? part = child.LocalName switch {
                    "r" or "fld" => child.ChildText(OfficeXmlNamespaces.DrawingML, "t") ?? string.Empty,
                    "br" => Environment.NewLine,
                    _ => null
                };
                if (part == null) continue;
                if (builder != null) {
                    builder.Append(part);
                } else if (single == null) {
                    single = part;
                } else {
                    builder = new System.Text.StringBuilder(single).Append(part);
                }
            }
            return builder?.ToString() ?? single ?? string.Empty;
        }

        /// <summary>Joins paragraph text with line breaks, as the text box and table cell <c>Text</c> getters return it.</summary>
        internal static string ReadBodyText(OfficeXmlNode textBody) {
            string? single = null;
            System.Text.StringBuilder? builder = null;
            foreach (OfficeXmlNode paragraph in textBody.Children(OfficeXmlNamespaces.DrawingML, "p")) {
                string text = ReadText(paragraph);
                if (builder != null) {
                    builder.Append(Environment.NewLine).Append(text);
                } else if (single == null) {
                    single = text;
                } else {
                    builder = new System.Text.StringBuilder(single).Append(Environment.NewLine).Append(text);
                }
            }
            return builder?.ToString() ?? single ?? string.Empty;
        }

        internal void ClearInlineContent() {
            OfficeXmlNode paragraph = Element;
            var soundIds = new List<string>();
            foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                if (child.NamespaceId != OfficeXmlNamespaces.DrawingML || child.LocalName is not ("r" or "br" or "fld")) continue;
                CollectSoundIds(child, soundIds);
                child.Remove();
            }
            MarkEdited();
            PowerPointPartRef owner = OwnerPartRef;
            if (owner.IsNone) return;
            foreach (string id in soundIds) owner.RemoveRelationshipIfUnused(id, default);
        }

        private static void CollectSoundIds(OfficeXmlNode element, List<string> ids) {
            foreach (OfficeXmlNode child in element.Children()) {
                if (child.Is(OfficeXmlNamespaces.DrawingML, "snd") && child.Attribute(OfficeXmlNamespaces.Relationships, "embed") is { Length: > 0 } id && !ids.Contains(id)) ids.Add(id);
                CollectSoundIds(child, ids);
            }
        }

        /// <summary>
        /// Appends text as a new run and returns that run. Formatting the returned run formats only that text;
        /// line breaks in <paramref name="text"/> stay part of the same run.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointTextRun AddText(string text) => InsertRun(text);

        /// <summary>
        /// Runs within the paragraph.
        /// </summary>
        public IReadOnlyList<PowerPointTextRun> Runs {
            get {
                var runs = new List<PowerPointTextRun>();
                foreach (OfficeXmlNode run in Element.Children(OfficeXmlNamespaces.DrawingML, "r")) runs.Add(RunFor(run));
                return runs;
            }
        }

        private OfficeXmlNode Properties => PropertiesElement;

        /// <summary>The <c>a:pPr</c> element, or none. It precedes the text, so a paragraph without one is not searched to its end.</summary>
        internal OfficeXmlNode PropertiesElement {
            get {
                foreach (OfficeXmlNode child in Element.Children()) {
                    if (child.Is(OfficeXmlNamespaces.DrawingML, "pPr")) return child;
                    if (child.Is(OfficeXmlNamespaces.DrawingML, "r") || child.Is(OfficeXmlNamespaces.DrawingML, "br")
                        || child.Is(OfficeXmlNamespaces.DrawingML, "fld")) break;
                }
                return default;
            }
        }

        private OfficeXmlNode EnsureProperties() {
            OfficeXmlNode properties = Element.GetOrAddChild(OfficeXmlNamespaces.DrawingML, "pPr", ATextParagraphView.Order);
            MarkEdited();
            return properties;
        }

        private void SetProperty(string attribute, string? value) => EnsureProperties().SetAttribute(attribute, value);

        /// <summary>
        /// Gets or sets paragraph alignment.
        /// </summary>
        public OfficeAlignment? Alignment {
            get => PowerPointTextValueMaps.ReadAlignment(Properties.Attribute("algn"));
            set => SetProperty("algn", PowerPointTextValueMaps.WriteAlignment(value));
        }

        /// <summary>
        /// Gets or sets the explicit right-to-left paragraph direction.
        /// </summary>
        public bool? RightToLeft {
            get => Properties.BooleanAttribute("rtl");
            set => SetProperty("rtl", OfficeXmlViewValues.Format(value));
        }

        /// <summary>
        /// Sets paragraph alignment and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetAlignment(OfficeAlignment alignment) {
            Alignment = alignment;
            return this;
        }

        /// <summary>
        /// Gets or sets the bullet/list level (0-8).
        /// </summary>
        public int? Level {
            get => Properties.Int32Attribute("lvl");
            set {
                SetProperty("lvl", OfficeXmlViewValues.Format(value));
                ContinueList();
            }
        }

        /// <summary>
        /// Sets the bullet/list level and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetLevel(int level) {
            Level = level;
            return this;
        }

        /// <summary>
        /// Gets the character bullet assigned to this paragraph, when present.
        /// </summary>
        public string? BulletCharacter => Properties.Child(OfficeXmlNamespaces.DrawingML, "buChar").Attribute("char");

        private OfficeXmlNode AutoNumber => Properties.Child(OfficeXmlNamespaces.DrawingML, "buAutoNum");

        /// <summary>
        /// Gets whether the paragraph uses PowerPoint auto-numbering.
        /// </summary>
        public bool IsNumbered => !AutoNumber.IsNone;

        /// <summary>
        /// Gets the PowerPoint automatic-numbering scheme assigned to this paragraph, when present.
        /// </summary>
        public PowerPointNumberingScheme? NumberingScheme =>
            AutoNumber.Attribute("type") is { } token && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out PowerPointNumberingScheme scheme)
                ? scheme : null;

        /// <summary>
        /// Gets the explicit PowerPoint numbering start value, when present.
        /// </summary>
        public int? NumberingStartAt => AutoNumber.Int32Attribute("startAt");

        /// <summary>
        /// Gets or sets the first-line indent relative to <see cref="IndentStart"/>; a negative value hangs the first line.
        /// </summary>
        public global::OfficeIMO.OfficeLength? FirstLineIndent {
            get => FromTextCoordinate(Properties.Int32Attribute("indent"));
            set => SetProperty("indent", OfficeXmlViewValues.Format(ToTextCoordinate(value)));
        }

        /// <summary>
        /// Gets or sets the indent from the leading edge of the text box.
        /// </summary>
        public global::OfficeIMO.OfficeLength? IndentStart {
            get => FromTextCoordinate(Properties.Int32Attribute("marL"));
            set => SetProperty("marL", OfficeXmlViewValues.Format(ToTextCoordinate(value)));
        }

        /// <summary>
        /// Sets indentation and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetFirstLineIndent(global::OfficeIMO.OfficeLength value) {
            FirstLineIndent = value;
            return this;
        }

        /// <summary>
        /// Sets left margin and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetIndentStart(global::OfficeIMO.OfficeLength value) {
            IndentStart = value;
            return this;
        }

        /// <summary>
        /// Sets a hanging indent and returns the paragraph for chaining.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetHangingIndent(global::OfficeIMO.OfficeLength value) {
            int margin = checked((int)value.ToEmus());
            int indent = checked(-margin);
            OfficeXmlNode properties = EnsureProperties();
            properties.SetInt32Attribute("marL", margin);
            properties.SetInt32Attribute("indent", indent);
            return this;
        }

        // The a:spcPts or a:spcPct value inside a spacing element (a:lnSpc, a:spcBef, a:spcAft).
        private int? SpacingValue(string spacing, string kind) =>
            Properties.Child(OfficeXmlNamespaces.DrawingML, spacing).Child(OfficeXmlNamespaces.DrawingML, kind).Int32Attribute("val");

        // Replaces a spacing element with one holding a single a:spcPts or a:spcPct; null removes it.
        private void SetSpacing(string spacing, string kind, int? value) {
            OfficeXmlNode properties = EnsureProperties();
            properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, spacing);
            if (value == null) return;
            OfficeXmlNode element = properties.CreateElement(OfficeXmlNamespaces.DrawingML, spacing);
            element.Append(element.CreateElement(OfficeXmlNamespaces.DrawingML, kind)).SetInt32Attribute("val", value);
            properties.InsertOrdered(element, ATextParagraphPropertiesView.Order);
        }

        /// <summary>
        /// Gets or sets line spacing: a multiple of the line height or an exact height. DrawingML has no minimum
        /// height, so <see cref="OfficeLineSpacing.AtLeast" /> is stored as an exact height. Null removes it.
        /// </summary>
        public OfficeLineSpacing? LineSpacing {
            get => ExactLineSpacing is { } height ? OfficeLineSpacing.Exact(height)
                : LineSpacingMultiple is { } multiple ? OfficeLineSpacing.Multiple(multiple) : null;
            set {
                if (value is not { } spacing) {
                    SetSpacing("lnSpc", "spcPts", null);
                } else if (spacing.MultipleValue is { } multiple) {
                    LineSpacingMultiple = multiple;
                } else {
                    ExactLineSpacing = spacing.Height;
                }
            }
        }

        // Line spacing stored as an exact height (a:spcPts).
        internal global::OfficeIMO.OfficeLength? ExactLineSpacing {
            get => FromSpacingPoints(SpacingValue("lnSpc", "spcPts"));
            set => SetSpacing("lnSpc", "spcPts", value == null ? null : ToSpacingPoints(value.Value));
        }

        // Line spacing stored as a multiple of the line height (a:spcPct).
        internal double? LineSpacingMultiple {
            get => FromSpacingPercent(SpacingValue("lnSpc", "spcPct")) is >= 0D and var multiple ? multiple : null;
            set => SetSpacing("lnSpc", "spcPct", value == null ? null : ToSpacingPercent(value.Value));
        }

        /// <summary>
        /// Sets line spacing and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetLineSpacing(OfficeLineSpacing value) {
            LineSpacing = value;
            return this;
        }

        /// <summary>
        /// Gets or sets space before the paragraph as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? SpacingBefore {
            get => FromSpacingPoints(SpacingValue("spcBef", "spcPts"));
            set => SetSpacing("spcBef", "spcPts", value == null ? null : ToSpacingPoints(value.Value));
        }

        /// <summary>
        /// Sets space before the paragraph and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetSpacingBefore(global::OfficeIMO.OfficeLength value) {
            SpacingBefore = value;
            return this;
        }

        /// <summary>
        /// Gets or sets space after the paragraph as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? SpacingAfter {
            get => FromSpacingPoints(SpacingValue("spcAft", "spcPts"));
            set => SetSpacing("spcAft", "spcPts", value == null ? null : ToSpacingPoints(value.Value));
        }

        /// <summary>
        /// Sets space after the paragraph and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetSpacingAfter(global::OfficeIMO.OfficeLength value) {
            SpacingAfter = value;
            return this;
        }

        /// <summary>
        /// Sets the bold property of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetBold(bool value = true) {
            FormatRuns(run => run.Bold = value);
            return this;
        }

        /// <summary>
        /// Sets the italic property of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetItalic(bool value = true) {
            FormatRuns(run => run.Italic = value);
            return this;
        }

        /// <summary>
        /// Sets the underline property of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetUnderline(bool value = true) {
            FormatRuns(run => run.Underline = value);
            return this;
        }

        /// <summary>Sets the exact underline on all runs. Null removes direct underline formatting.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetUnderlineStyle(OfficeTextDecorationStyle? value) {
            _ = PowerPointTextValueMaps.WriteUnderline(value);
            FormatRuns(run => run.UnderlineStyle = value);
            return this;
        }

        /// <summary>Sets the exact strike on all runs. Null removes direct strike formatting.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetStrikethroughStyle(OfficeTextDecorationStyle? value) {
            _ = PowerPointTextValueMaps.WriteStrikethrough(value);
            FormatRuns(run => run.StrikethroughStyle = value);
            return this;
        }

        /// <summary>
        /// Sets the strikethrough property of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetStrikethrough(bool value = true) {
            FormatRuns(run => run.Strikethrough = value);
            return this;
        }

        /// <summary>
        /// Sets the font size of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetFontSize(global::OfficeIMO.OfficeLength size) {
            FormatRuns(run => run.FontSize = size);
            PowerPointTextContent.SetMarkSize(Element, PowerPointTextDefaults.ToDrawingFontSize(size.ToPoints(), nameof(size)));
            return this;
        }

        /// <summary>
        /// Sets the font family of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetFontFamily(string fontFamily) {
            FormatRuns(run => run.FontFamily = fontFamily);
            return this;
        }

        /// <summary>
        /// Sets the color of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetColor(global::OfficeIMO.OfficeColor color) {
            FormatRuns(run => run.Color = color);
            return this;
        }

        /// <summary>
        /// Sets the background (highlight) color of every run in the paragraph and returns the paragraph for chaining.
        /// Use the run returned by <see cref="AddText(string)"/> to format a single run.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetBackgroundColor(global::OfficeIMO.OfficeColor color) {
            FormatRuns(run => run.BackgroundColor = color);
            return this;
        }

        /// <summary>
        /// Sets the paragraph text and returns the paragraph for chaining.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetText(string text) {
            Text = text;
            return this;
        }

        /// <summary>
        /// Gets or sets the bullet font name.
        /// </summary>
        public string? BulletFontFamily {
            get => Properties.Child(OfficeXmlNamespaces.DrawingML, "buFont").Attribute("typeface");
            set {
                OfficeXmlNode properties = EnsureProperties();
                properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "buFont");
                if (!string.IsNullOrWhiteSpace(value)) {
                    properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buFont", ATextParagraphPropertiesView.Order).SetAttribute("typeface", value);
                }
            }
        }

        /// <summary>
        /// Gets or sets the bullet size as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? BulletSize {
            get {
                int? size = Properties.Child(OfficeXmlNamespaces.DrawingML, "buSzPts").Int32Attribute("val");
                return size.HasValue ? global::OfficeIMO.OfficeLength.Points(size.Value / 100D) : (global::OfficeIMO.OfficeLength?)null;
            }
            set {
                int? size = value.HasValue ? ToSpacingPoints(value.Value) : null;
                OfficeXmlNode properties = EnsureProperties();
                properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "buSzPts");
                properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "buSzPct");
                if (value != null) {
                    properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buSzPts", ATextParagraphPropertiesView.Order).SetInt32Attribute("val", size);
                }
            }
        }

        /// <summary>
        /// Gets or sets the bullet size in percent (100 = 100%).
        /// </summary>
        public int? BulletSizePercent {
            get {
                int? size = Properties.Child(OfficeXmlNamespaces.DrawingML, "buSzPct").Int32Attribute("val");
                return size != null ? size / 1000 : null;
            }
            set {
                OfficeXmlNode properties = EnsureProperties();
                properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "buSzPct");
                properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "buSzPts");
                if (value != null) {
                    properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buSzPct", ATextParagraphPropertiesView.Order).SetInt32Attribute("val", value.Value * 1000);
                }
            }
        }

        /// <summary>
        /// Sets the bullet font and returns the paragraph for chaining.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointParagraph SetBulletFontFamily(string fontFamily) {
            BulletFontFamily = fontFamily;
            return this;
        }

        /// <summary>
        /// Sets the bullet size and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetBulletSize(global::OfficeIMO.OfficeLength size) {
            BulletSize = size;
            return this;
        }

        /// <summary>
        /// Sets the bullet size in percent (100 = 100%) and returns the paragraph for chaining.
        /// </summary>
        internal PowerPointParagraph SetBulletSizePercent(int percent) {
            BulletSizePercent = percent;
            return this;
        }

        /// <summary>Gives the bullet or number a color of its own.</summary>
        internal void SetBulletColor(global::OfficeIMO.OfficeColor color) {
            OfficeXmlNode properties = EnsureProperties();
            properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "buClr");
            OfficeXmlNode bullet = properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buClr", ATextParagraphPropertiesView.Order);
            bullet.Append(bullet.CreateElement(OfficeXmlNamespaces.DrawingML, "srgbClr")).SetAttribute("val", color.ToRgbHex().TrimStart('#'));
            MarkEdited();
        }

        /// <summary>
        /// Applies a character bullet to the paragraph.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBullet(char bulletChar = '•') {
            OfficeXmlNode properties = EnsureProperties();
            ClearBulletInternal(properties);
            properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buChar", ATextParagraphPropertiesView.Order).SetAttribute("char", bulletChar.ToString());
        }

        /// <summary>Shows a picture of the paragraph's part in front of the paragraph.</summary>
        internal void SetPictureBullet(string relationshipId) {
            OfficeXmlNode properties = EnsureProperties();
            ClearBulletInternal(properties);
            OfficeXmlNode bullet = properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buBlip", ATextParagraphPropertiesView.Order);
            bullet.Append(bullet.CreateElement(OfficeXmlNamespaces.DrawingML, "blip")).SetAttribute(OfficeXmlNamespaces.Relationships, "embed", relationshipId);
            MarkEdited();
        }

        /// <summary>Sets a paragraph attribute that has no property of its own.</summary>
        internal void SetLayoutAttribute(string name, string? value) {
            EnsureProperties().SetAttribute(name, value);
            MarkEdited();
        }

        /// <summary>
        /// Applies the numbering style and continues the list unless a start value is supplied.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetNumbered(PowerPointNumberingScheme style, int? start = null) {
            OfficeXmlNode properties = EnsureProperties();
            ClearBulletInternal(properties);
            OfficeXmlNode numbered = properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buAutoNum", ATextParagraphPropertiesView.Order);
            numbered.SetAttribute("type", style.ToOpenXmlToken());
            // PowerPoint goes on with a list only when each item repeats its start value.
            _continues = start == null ? style : null;
            if (start.HasValue) numbered.SetInt32Attribute("startAt", start.Value);
            else ContinueList();
        }

        // The scheme of a numbered item without a start value of its own, which goes on with the list of its level.
        private PowerPointNumberingScheme? _continues;

        private void ContinueList() {
            if (_continues is { } style && AutoNumber.Exists) AutoNumber.SetInt32Attribute("startAt", PreviousListStart(style) is > 1 and var start ? start : null);
        }

        // The start value of the list that the paragraph before this one, on the same level, belongs to.
        private int? PreviousListStart(PowerPointNumberingScheme style) {
            for (OfficeXmlNode previous = Element.PreviousSibling; previous.Is(OfficeXmlNamespaces.DrawingML, "p"); previous = previous.PreviousSibling) {
                OfficeXmlNode properties = previous.Child(OfficeXmlNamespaces.DrawingML, "pPr");
                int level = properties.Int32Attribute("lvl") ?? 0;
                if (level > (Level ?? 0)) continue;
                OfficeXmlNode numbering = properties.Child(OfficeXmlNamespaces.DrawingML, "buAutoNum");
                return level == (Level ?? 0) && numbering.Attribute("type") == style.ToOpenXmlToken() ? numbering.Int32Attribute("startAt") : null;
            }
            return null;
        }

        /// <summary>
        /// Applies a default auto-numbered bullet (Arabic period) to the paragraph.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetNumbered(int start = 1) {
            SetNumbered(PowerPointNumberingScheme.ArabicPeriod, start);
        }

        /// <summary>
        /// Clears any bullet/numbering from the paragraph.
        /// </summary>
        public void ClearBullet() {
            OfficeXmlNode properties = EnsureProperties();
            ClearBulletInternal(properties);
            properties.AddOrdered(OfficeXmlNamespaces.DrawingML, "buNone", ATextParagraphPropertiesView.Order);
        }

        /// <summary>
        /// Applies <paramref name="format"/> to every run in the paragraph. A paragraph without runs gets one empty,
        /// formatted run, as PowerPoint stores an empty formatted line.
        /// </summary>
        internal void FormatRuns(Action<PowerPointTextRun> format) {
            List<OfficeXmlNode> runs = Element.Children(OfficeXmlNamespaces.DrawingML, "r").ToList();
            if (runs.Count == 0) {
                format(InsertRun(string.Empty));
                return;
            }
            foreach (OfficeXmlNode run in runs) {
                format(RunFor(run));
            }
        }

        /// <summary>
        /// Adds a run with <paramref name="text"/> before the end paragraph properties, carrying a copy of
        /// <paramref name="properties"/> when given, and returns it.
        /// </summary>
        internal PowerPointTextRun InsertRun(string? text, OfficeXmlNode properties = default) {
            OfficeXmlNode paragraph = Element;
            OfficeXmlNode run = paragraph.CreateElement(OfficeXmlNamespaces.DrawingML, "r");
            run.Append(run.CreateElement(OfficeXmlNamespaces.DrawingML, "t"));
            run = paragraph.InsertBefore(run, paragraph.Child(OfficeXmlNamespaces.DrawingML, "endParaRPr"));
            PowerPointTextContent.ApplyProperties(run, properties);
            MarkEdited();
            PowerPointTextRun wrapper = RunFor(run);
            wrapper.Text = text ?? string.Empty;
            return wrapper;
        }

        private static readonly string[] BulletElements = { "buFont", "buSzPts", "buSzPct", "buChar", "buAutoNum", "buBlip", "buNone" };

        private static void ClearBulletInternal(OfficeXmlNode properties) {
            foreach (string name in BulletElements) properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, name);
        }

        private static int? ToTextCoordinate(global::OfficeIMO.OfficeLength? length) {
            return length != null
                ? checked((int)length.Value.ToEmus())
                : null;
        }

        private static global::OfficeIMO.OfficeLength? FromTextCoordinate(int? value) {
            return value.HasValue ? global::OfficeIMO.OfficeLength.Emus(value.Value) : (global::OfficeIMO.OfficeLength?)null;
        }

        private static int ToSpacingPoints(global::OfficeIMO.OfficeLength length) {
            double units = Math.Round(length.ToPoints() * 100D);
            if (length < OfficeLength.Zero || units > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(length));
            return (int)units;
        }

        private static global::OfficeIMO.OfficeLength? FromSpacingPoints(int? value) {
            return value.HasValue ? global::OfficeIMO.OfficeLength.Points(value.Value / 100D) : (global::OfficeIMO.OfficeLength?)null;
        }

        private static int ToSpacingPercent(double multiplier) {
            double units = Math.Round(multiplier * 100000D);
            if (double.IsNaN(units) || multiplier < 0D || units > int.MaxValue) throw new ArgumentOutOfRangeException(nameof(multiplier));
            return (int)units;
        }

        private static double? FromSpacingPercent(int? value) {
            return value != null ? value.Value / 100000d : null;
        }

    }
}
