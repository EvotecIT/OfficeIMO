namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private readonly List<(PowerPointShape Shape, PowerPointLayoutBox Applied)> _authoringContent = new();
        private PowerPointLayoutSlide? _authoringHeader;
        // The text box under the title: added by AddSubtitle, or split from a title too long for its frame.
        private (PowerPointTextBox Shape, PowerPointLayoutBox Applied, bool FromTitle)? _authoringSubtitle;

        private PowerPointLayoutContext AuthoringContext() {
            PowerPointDocument document = OwnerDocument ?? throw new InvalidOperationException("Automatic placement requires an attached slide.");
            return new PowerPointLayoutContext(document, document.LayoutTheme);
        }

        private PowerPointLayoutSlide AuthoringHeader(string? title = null) {
            if (_authoringHeader != null && title == null) return _authoringHeader;
            var header = new PowerPointLayoutSlide { Title = title, Layout = PowerPointLayout.TitleAndContent };
            PowerPointSlideLayoutInfo? layout = GetLayoutInfo();
            // The implicit Modern layout keeps automatic title fitting; an imported template retains its authored frame.
            if (layout.HasValue && OwnerDocument?.OwnsLayoutTheme == false) header.TemplateLayout = OwnerDocument.InspectTemplate().Masters
                .SelectMany(master => master.Layouts)
                .FirstOrDefault(item => item.MasterIndex == layout.Value.MasterIndex && item.LayoutIndex == layout.Value.LayoutIndex);
            return header;
        }

        private double AuthoringHeaderBottom() => TextBoxes
            .Where(shape => !shape.Hidden && (shape.PlaceholderType == PowerPointPlaceholderType.Title || shape.PlaceholderType == PowerPointPlaceholderType.CenteredTitle))
            .Concat(LiveSubtitle() is { Hidden: false } subtitle ? new[] { subtitle } : Array.Empty<PowerPointTextBox>())
            .Select(shape => shape.TryGetExportBoundsPoints(out _, out double top, out _, out double height) ? top + height : 0D)
            .DefaultIfEmpty(0D).Max();

        private PowerPointLayoutRect[] AuthoringFrames(PowerPointLayoutContext context, PowerPointLayoutSlide content, int count, double titleBottom) =>
            PowerPointLayoutEngine.AuthoringFrames(context, content, count, titleBottom, TemplateSubtitleFrame());

        /// <summary>The frame of a subtitle that fills a layout placeholder. It stays where the template puts it.</summary>
        private PowerPointLayoutRect? TemplateSubtitleFrame() {
            PowerPointTextBox? subtitle = TextBoxes.FirstOrDefault(shape => !shape.Hidden && shape.PlaceholderType == PowerPointPlaceholderType.SubTitle);
            return subtitle != null && subtitle.TryGetExportBoundsPoints(out double left, out double top, out double width, out double height)
                ? new PowerPointLayoutRect(left, top, width, height) : null;
        }

        private PowerPointLayoutBox GetAuthoringTitleBounds(string text) {
            PowerPointLayoutContext context = AuthoringContext();
            PowerPointLayoutSlide content = AuthoringHeader(text);
            PowerPointLayoutEngine.HeaderGeometry header = PowerPointLayoutEngine.MeasureHeader(context, content);
            PowerPointLayoutBox? template = PowerPointLayoutEngine.TemplateTitleBounds(context, content);
            return template ?? PowerPointLayoutEngine.PhysicalBox(new PowerPointLayoutRect(context.Grid.X(1), header.TitleY,
                context.Grid.W(10), header.TitleLines * header.TitleSize * context.Style(PowerPointTextRole.Title).LineHeight + 8D));
        }

        private PowerPointTextBox AddAuthoringTitle(string text) {
            if (TextBoxes.Any(shape => shape.PlaceholderType == PowerPointPlaceholderType.Title || shape.PlaceholderType == PowerPointPlaceholderType.CenteredTitle))
                throw new InvalidOperationException("Automatic placement supports one title. Use explicit geometry for additional titles.");
            PowerPointLayoutContext context = AuthoringContext();
            PowerPointLayoutSlide header = AuthoringHeader(text);
            PowerPointTextBox? subtitle = LiveSubtitle();
            if (subtitle != null) header.Subtitle = _authoringHeader?.Subtitle;
            // Validate the measured title/content combination before mutating the native shape tree.
            AuthoringFrames(context, header, Math.Max(1, _authoringContent.Count), 0D);
            int originalCount = Shapes.Count;
            try {
                PowerPointLayoutEngine.RenderHeader(context, new PowerPointLayoutWriter(this, context.Theme), header, decorate: false, subtitle: subtitle == null);
                PowerPointTextBox title = TextBoxes.LastOrDefault(shape => shape.PlaceholderType == PowerPointPlaceholderType.Title ||
                    shape.PlaceholderType == PowerPointPlaceholderType.CenteredTitle)
                    ?? new PowerPointLayoutWriter(this, context.Theme).Text("Title",
                        new PowerPointLayoutRect(context.Grid.X(1), context.Grid.Y(2), context.Grid.W(10),
                            context.Style(PowerPointTextRole.Title).Size * context.Style(PowerPointTextRole.Title).LineHeight + 8D),
                        context.Paragraph(text, PowerPointTextRole.Title), placeholder: "<p:ph type=\"title\"/>");
                PowerPointLayoutSlide? previous = _authoringHeader;
                _authoringHeader = header;
                try {
                    if (subtitle == null && !string.IsNullOrWhiteSpace(header.Subtitle)) {
                        PowerPointTextBox split = TextBoxes.Last(shape => !ReferenceEquals(shape, title) && shape.PlaceholderType == null);
                        _authoringSubtitle = (split, split.Bounds, true);
                    }
                    ReflowAuthoringContent();
                } catch {
                    _authoringHeader = previous;
                    if (subtitle == null) _authoringSubtitle = null;
                    throw;
                }
                return title;
            } catch {
                foreach (PowerPointShape shape in Shapes.Skip(originalCount).ToArray()) RemoveShape(shape);
                throw;
            }
        }

        private PowerPointTextBox? LiveSubtitle() =>
            _authoringSubtitle is { } entry && Shapes.Contains(entry.Shape) ? entry.Shape : null;

        private PowerPointTextBox AddAuthoringSubtitle(string text) {
            PowerPointTextBox? existing = LiveSubtitle();
            if (existing != null && !_authoringSubtitle!.Value.FromTitle || GetPlaceholder(PowerPointPlaceholderType.SubTitle) != null)
                throw new InvalidOperationException("The slide already has a subtitle. Edit its text box, or use AddTextBox for more text.");
            PowerPointLayoutContext context = AuthoringContext();
            // A template layout with its own subtitle placeholder decides where the subtitle goes and how it looks.
            if (OwnerDocument!.OwnsLayoutTheme == false &&
                GetLayoutPlaceholder(PowerPointPlaceholderType.SubTitle) is { Bounds: { } placeholderBounds } placeholder) {
                PowerPointTextBox native = AddTextBox(text, placeholderBounds);
                native.Name = placeholder.Name;
                native.PlaceholderType = placeholder.PlaceholderType;
                native.PlaceholderIndex = placeholder.PlaceholderIndex;
                try {
                    ReflowAuthoringContent();
                } catch {
                    RemoveShape(native);
                    throw;
                }
                return native;
            }

            PowerPointLayoutSlide header = _authoringHeader ?? AuthoringHeader();
            string? split = header.Subtitle;
            // A long title already moved its second part here, so the subtitle follows it in the same text box.
            header.Subtitle = existing != null ? split + "\n" + text : text;
            PowerPointTextBox? added = null;
            PowerPointLayoutSlide? previousHeader = _authoringHeader;
            var previousSubtitle = _authoringSubtitle;
            try {
                PruneAuthoringContent();
                AuthoringFrames(context, header, Math.Max(1, _authoringContent.Count), 0D);
                PowerPointLayoutRect frame = AuthoringSubtitleFrame(context, header);
                added = new PowerPointLayoutWriter(this, context.Theme).Text("Subtitle", frame,
                    context.Paragraph(header.Subtitle, PowerPointTextRole.Subtitle));
                _authoringHeader = header;
                _authoringSubtitle = (added, added.Bounds, false);
                if (existing != null) existing.Hidden = true;
                ReflowAuthoringContent();
                if (existing != null) RemoveShape(existing);
                return added;
            } catch {
                if (existing != null) existing.Hidden = false;
                if (added != null) RemoveShape(added);
                header.Subtitle = split;
                _authoringHeader = previousHeader;
                _authoringSubtitle = previousSubtitle;
                throw;
            }
        }

        private PowerPointLayoutRect AuthoringSubtitleFrame(PowerPointLayoutContext context, PowerPointLayoutSlide header) {
            PowerPointLayoutRect frame = PowerPointLayoutEngine.SubtitleFrame(context, header, PowerPointLayoutEngine.MeasureHeader(context, header));
            if (header.Title != null) return frame;
            // A title with its own geometry keeps it; the subtitle goes below it.
            double bottom = TextBoxes
                .Where(shape => !shape.Hidden && (shape.PlaceholderType is PowerPointPlaceholderType.Title or PowerPointPlaceholderType.CenteredTitle))
                .Select(shape => shape.TryGetExportBoundsPoints(out _, out double top, out _, out double height) ? top + height : 0D)
                .DefaultIfEmpty(0D).Max();
            return bottom > frame.Y ? new PowerPointLayoutRect(frame.X, bottom + 6D, frame.Width, frame.Height) : frame;
        }

        /// <summary>Moves a subtitle that was placed automatically below the current title; a moved one stays where it is.</summary>
        private void ReflowAuthoringSubtitle() {
            PowerPointTextBox? shape = LiveSubtitle();
            if (shape == null || _authoringHeader == null || !SameAuthoringBounds(shape.Bounds, _authoringSubtitle!.Value.Applied)) return;
            shape.Bounds = PowerPointLayoutEngine.PhysicalBox(AuthoringSubtitleFrame(AuthoringContext(), _authoringHeader));
            _authoringSubtitle = (shape, shape.Bounds, _authoringSubtitle.Value.FromTitle);
        }

        private void PreflightTitleReflow(OfficeLength top, OfficeLength height) {
            PruneAuthoringContent();
            if (_authoringContent.Count == 0) return;
            AuthoringFrames(AuthoringContext(), AuthoringHeader(), _authoringContent.Count,
                Math.Max(AuthoringHeaderBottom(), (top + height).ToPoints()));
        }

        private PowerPointLayoutBox GetAuthoringContentBounds(bool automatic) {
            if (automatic) {
                PruneAuthoringContent();
                if (_authoringContent.Count >= 2)
                    throw new InvalidOperationException("Automatic placement supports two content objects. Use another slide or explicit geometry.");
            }
            PowerPointLayoutRect[] frames = AuthoringFrames(AuthoringContext(), AuthoringHeader(),
                automatic ? _authoringContent.Count + 1 : 1, AuthoringHeaderBottom());
            return PowerPointLayoutEngine.PhysicalBox(frames[automatic ? _authoringContent.Count : 0]);
        }

        private void AttachAuthoringContent(PowerPointShape shape) {
            _authoringContent.Add((shape, shape.Bounds));
            ReflowAuthoringContent();
        }

        /// <summary>Caller geometry edits and removals end automatic ownership; the native objects remain authoritative.</summary>
        private void PruneAuthoringContent() => _authoringContent.RemoveAll(entry =>
            !Shapes.Contains(entry.Shape) || !SameAuthoringBounds(entry.Shape.Bounds, entry.Applied));

        private static bool SameAuthoringBounds(PowerPointLayoutBox left, PowerPointLayoutBox right) =>
            left.Left == right.Left && left.Top == right.Top && left.Width == right.Width && left.Height == right.Height;

        private void ReflowAuthoringContent() {
            ReflowAuthoringSubtitle();
            PruneAuthoringContent();
            if (_authoringContent.Count == 0) return;
            PowerPointLayoutRect[] frames = AuthoringFrames(AuthoringContext(), AuthoringHeader(),
                _authoringContent.Count, AuthoringHeaderBottom());
            for (int i = 0; i < _authoringContent.Count; i++) {
                PowerPointShape shape = _authoringContent[i].Shape;
                double[]? columns = shape is PowerPointTable table
                    ? Enumerable.Range(0, table.ColumnCount).Select(column => (double)table.GetColumnWidth(column).ToEmus()).ToArray() : null;
                double[]? rows = shape is PowerPointTable rowTable
                    ? Enumerable.Range(0, rowTable.RowCount).Select(row => (double)rowTable.GetRowHeight(row).ToEmus()).ToArray() : null;
                shape.Bounds = PowerPointLayoutEngine.PhysicalBox(frames[i]);
                if (shape is PowerPointTable resized) {
                    resized.SetColumnWidthsByRatio(columns!);
                    resized.SetRowHeightsByRatio(rows!);
                }
                _authoringContent[i] = (shape, shape.Bounds);
            }
        }
    }
}
