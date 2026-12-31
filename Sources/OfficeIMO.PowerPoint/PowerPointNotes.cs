using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents notes for a slide.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class PowerPointNotes {
        private const int P = OfficeXmlNamespaces.PresentationML;
        private const int D = OfficeXmlNamespaces.DrawingML;

        private readonly PowerPointSlide _slide;

        internal PowerPointNotes(PowerPointSlide slide) {
            _slide = slide;
        }

        // The slide's notes slide part when it has one, or none; a relationship to a part that holds no p:notes doesn't count,
        // which is how HasSpeakerNotes reads it.
        private PowerPointPartRef ExistingNotesPart {
            get {
                PowerPointPartRef notes = _slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
                return notes.Root.Is(P, "notes") ? notes : default;
            }
        }

        // The notes slide part, created as the notes model first uses it when the slide has none.
        private PowerPointPartRef EnsureNotesPart() =>
            _slide.OwnerDocument?.EnsureNotesSlidePart(_slide) ?? throw new InvalidOperationException("The slide is not part of a presentation.");

        // The p:spTree of a notes slide, or none.
        private static OfficeXmlNode ShapeTreeOf(PowerPointPartRef notes) => notes.Root.Child(P, "cSld").Child(P, "spTree");

        /// <summary>
        ///     Gets or sets the notes text. Reading never adds a notes part; a slide without notes reads as empty.
        /// </summary>
        public string Text {
            get {
                PowerPointPartRef notes = ExistingNotesPart;
                if (notes.IsNone) return string.Empty;
                OfficeXmlNode shape = GetNotesTextShape(ShapeTreeOf(notes));
                return ReadParagraphs(shape.Child(P, "txBody"), Environment.NewLine, skipBlank: false);
            }
            set => SetParagraphs(PowerPointTextContent.SplitParagraphs(value));
        }

        /// <summary>Gets the paragraphs in the existing speaker-notes text body without creating a notes part.</summary>
        public IReadOnlyList<PowerPointParagraph> Paragraphs {
            get {
                PowerPointPartRef notes = ExistingNotesPart;
                var paragraphs = new List<PowerPointParagraph>();
                if (notes.IsNone) return paragraphs;
                PowerPointPartRef slide = _slide.PartRef;
                foreach (OfficeXmlNode paragraph in GetNotesTextShape(ShapeTreeOf(notes)).Child(P, "txBody").Children(D, "p")) {
                    paragraphs.Add(new PowerPointParagraph(paragraph, slide, notes, _slide));
                }
                return paragraphs;
            }
        }

        /// <summary>Replaces the speaker notes with paragraphs that can be further styled through their typed runs.</summary>
        public IReadOnlyList<PowerPointParagraph> SetParagraphs(IEnumerable<string> paragraphs) {
            ArgumentNullException.ThrowIfNull(paragraphs);
            // The texts are read before anything changes, so a source that reads the notes sees them as they were.
            List<string> texts = paragraphs as List<string> ?? paragraphs.ToList();

            PowerPointPartRef notes = EnsureNotesPart();
            OfficeXmlNode tree = EnsureShapeTree(notes.Root);
            OfficeXmlNode shape = GetNotesTextShape(tree);
            if (shape.IsNone) {
                shape = tree.InsertBefore(CreateNotesPlaceholderShape(tree, NextShapeId(tree)),
                    PowerPointSlide.FindTerminalExtension(tree, P));
            }
            OfficeXmlNode body = shape.Child(P, "txBody");
            if (body.IsNone) {
                body = shape.CreateElement(P, "txBody");
                body.Append(body.CreateElement(D, "bodyPr"));
                body.Append(body.CreateElement(D, "lstStyle"));
                body = shape.InsertOrdered(body, PShapeView.Order);
            }

            OfficeXmlNode template = body.Child(D, "p");
            OfficeXmlNode paragraphProperties = template.Child(D, "pPr");
            paragraphProperties = paragraphProperties.IsNone ? default : paragraphProperties.Clone();
            OfficeXmlNode endProperties = template.Child(D, "endParaRPr");
            endProperties = endProperties.IsNone ? default : endProperties.Clone();
            OfficeXmlNode runProperties = PowerPointTextBox.FirstRunProperties(template);
            runProperties = runProperties.IsNone ? default : runProperties.Clone();

            body.RemoveChildren(D, "p");
            if (texts.Count == 0) texts = new List<string> { string.Empty };
            PowerPointPartRef slide = _slide.PartRef;
            var result = new List<PowerPointParagraph>();
            foreach (string text in texts) {
                OfficeXmlNode paragraph = body.Append(body.CreateElement(D, "p"));
                if (!paragraphProperties.IsNone) paragraph.Append(paragraphProperties.Clone());
                PowerPointTextContent.InsertInlineContent(paragraph, text ?? string.Empty, runProperties, default);
                if (!endProperties.IsNone) paragraph.Append(endProperties.Clone());
                result.Add(new PowerPointParagraph(paragraph, slide, notes, _slide));
            }
            notes.MarkEdited();
            return result;
        }

        /// <summary>
        ///     Reads existing speaker notes without creating notes or notes-master parts when none exist.
        /// </summary>
        public bool TryGetText(out string text) {
            PowerPointPartRef notes = ExistingNotesPart;
            OfficeXmlNode body = notes.IsNone ? default : GetNotesTextShape(ShapeTreeOf(notes)).Child(P, "txBody");
            if (body.IsNone) {
                text = string.Empty;
                return false;
            }

            text = ReadParagraphs(body, Environment.NewLine, skipBlank: false);
            return text.Length > 0;
        }

        /// <summary>
        /// Tries to read speaker notes that already exist without creating a notes part.
        /// </summary>
        /// <param name="text">The existing speaker-notes text, or an empty string when none exists.</param>
        /// <returns><see langword="true"/> when non-empty speaker notes were found.</returns>
        public bool TryGetExistingText(out string text) {
            text = string.Empty;
            try {
                PowerPointPartRef notes = ExistingNotesPart;
                OfficeXmlNode tree = notes.IsNone ? default : ShapeTreeOf(notes);
                if (tree.IsNone) {
                    return false;
                }

                var blocks = new List<string>();
                AddShownText(tree, blocks);
                text = string.Join(Environment.NewLine + Environment.NewLine, blocks).Trim();
                return text.Length > 0;
            } catch {
                text = string.Empty;
                return false;
            }
        }

        /// <summary>Persists edits to the existing speaker notes part.</summary>

        // The notes slide's shape tree, with the group properties the model adds when they are missing.
        private static OfficeXmlNode EnsureShapeTree(OfficeXmlNode root) {
            OfficeXmlNode data = root.GetOrAddChild(P, "cSld", PNotesSlideView.Order);
            OfficeXmlNode tree = data.GetOrAddChild(P, "spTree", PCommonSlideDataView.Order);
            if (tree.Child(P, "nvGrpSpPr").IsNone) {
                OfficeXmlNode group = tree.CreateElement(P, "nvGrpSpPr");
                OfficeXmlNode drawing = group.Append(group.CreateElement(P, "cNvPr"));
                drawing.SetAttribute("id", "1");
                drawing.SetAttribute("name", "Notes Group Shape");
                group.Append(group.CreateElement(P, "cNvGrpSpPr"));
                group.Append(group.CreateElement(P, "nvPr"));
                tree.InsertBefore(group, tree.FirstChild);
            }
            if (tree.Child(P, "grpSpPr").IsNone) {
                OfficeXmlNode nonVisual = tree.Child(P, "nvGrpSpPr");
                tree.InsertBefore(CreateGroupShapeProperties(tree), nonVisual.NextNode());
            }
            return tree;
        }

        // The group properties a new shape tree gets: a transform with zero offset and extents for itself and its children.
        private static OfficeXmlNode CreateGroupShapeProperties(OfficeXmlNode context) {
            OfficeXmlNode properties = context.CreateElement(P, "grpSpPr");
            OfficeXmlNode transform = properties.Append(properties.CreateElement(D, "xfrm"));
            foreach ((string name, string first, string second) in new[] { ("off", "x", "y"), ("ext", "cx", "cy"), ("chOff", "x", "y"), ("chExt", "cx", "cy") }) {
                OfficeXmlNode point = transform.Append(transform.CreateElement(D, name));
                point.SetAttribute(first, "0");
                point.SetAttribute(second, "0");
            }
            return properties;
        }

        // The body placeholder the model adds to notes without one: an empty run and end properties in en-US.
        private static OfficeXmlNode CreateNotesPlaceholderShape(OfficeXmlNode context, uint id) {
            OfficeXmlNode shape = context.CreateElement(P, "sp");
            OfficeXmlNode nonVisual = shape.Append(shape.CreateElement(P, "nvSpPr"));
            OfficeXmlNode drawing = nonVisual.Append(nonVisual.CreateElement(P, "cNvPr"));
            drawing.SetAttribute("id", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
            drawing.SetAttribute("name", "Notes Placeholder 1");
            nonVisual.Append(nonVisual.CreateElement(P, "cNvSpPr")).Append(nonVisual.CreateElement(D, "spLocks")).SetAttribute("noGrp", "1");
            OfficeXmlNode placeholder = nonVisual.Append(nonVisual.CreateElement(P, "nvPr")).Append(nonVisual.CreateElement(P, "ph"));
            placeholder.SetAttribute("type", "body");
            placeholder.SetAttribute("idx", "1");
            shape.Append(shape.CreateElement(P, "spPr"));
            OfficeXmlNode body = shape.Append(shape.CreateElement(P, "txBody"));
            body.Append(body.CreateElement(D, "bodyPr"));
            body.Append(body.CreateElement(D, "lstStyle"));
            body.Append(PowerPointTableTextDefaults.CreateParagraph(body));
            return shape;
        }

        // One more than the largest drawing id in the shape tree.
        private static uint NextShapeId(OfficeXmlNode tree) {
            uint max = 0U;
            foreach (OfficeXmlNode drawing in tree.ContentDescendants(P, "cNvPr")) {
                if (drawing.UInt32Attribute("id") is { } id && id > max) max = id;
            }
            if (max == uint.MaxValue) throw new InvalidOperationException("The notes shape identifier space is exhausted.");
            return max + 1U;
        }

        // The body placeholder, or else the first shape with text.
        private static OfficeXmlNode GetNotesTextShape(OfficeXmlNode tree) {
            OfficeXmlNode withText = default;
            foreach (OfficeXmlNode shape in tree.Children(P, "sp")) {
                if (shape.Child(P, "nvSpPr").Child(P, "nvPr").Child(P, "ph").Attribute("type") == "body") return shape;
                if (withText.IsNone && !shape.Child(P, "txBody").IsNone) withText = shape;
            }
            return withText;
        }

        // The text of the shapes and tables of a notes page, also those in groups; a table has a line for each row and tabs between its cells.
        private static void AddShownText(OfficeXmlNode container, List<string> blocks) {
            foreach (OfficeXmlNode shape in PowerPointSlide.ShownElements(container)) {
                string? block = null;
                if (shape.Is(P, "sp")) block = ReadParagraphs(shape.Child(P, "txBody"), Environment.NewLine, skipBlank: true);
                else if (shape.Is(P, "grpSp")) AddShownText(shape, blocks);
                else if (shape.Is(P, "graphicFrame")) block = ReadTable(shape.Child(D, "graphic").Child(D, "graphicData").Child(D, "tbl"));
                if (!string.IsNullOrWhiteSpace(block)) blocks.Add(block!);
            }
        }

        private static string ReadTable(OfficeXmlNode table) {
            var rows = new List<List<string>>();
            foreach (OfficeXmlNode row in table.Children(D, "tr")) {
                var cells = new List<string>();
                foreach (OfficeXmlNode cell in row.Children(D, "tc")) cells.Add(ReadParagraphs(cell.Child(D, "txBody"), Environment.NewLine, skipBlank: true));
                rows.Add(cells);
            }
            return JoinTableRows(rows);
        }

        /// <summary>The text of a notes table from the text of its cells. Blank rows are left out, as blank paragraphs are.</summary>
        internal static string JoinTableRows(IEnumerable<IEnumerable<string>> rows) => string.Join(Environment.NewLine, rows
            .Select(cells => string.Join("\t", cells.Select(static cell => cell.Replace(Environment.NewLine, " "))))
            .Where(static row => !string.IsNullOrWhiteSpace(row)));

        // The text of a body's paragraphs joined by a separator, leaving out blank ones when asked.
        private static string ReadParagraphs(OfficeXmlNode body, string separator, bool skipBlank) {
            var paragraphs = new List<string>();
            foreach (OfficeXmlNode paragraph in body.Children(D, "p")) {
                string text = ReadParagraphText(paragraph);
                if (!skipBlank || !string.IsNullOrWhiteSpace(text)) paragraphs.Add(text);
            }
            return string.Join(separator, paragraphs);
        }

        /// <summary>The text of a notes paragraph: runs, fields and equations, with a new line for each break.</summary>
        internal static string ReadParagraphText(OfficeXmlNode paragraph) {
            var builder = new StringBuilder();
            foreach (OfficeXmlNode child in paragraph.Children()) {
                if (PowerPointEquationText.IsEquation(child)) builder.Append(PowerPointEquationText.Read(child));
                if (child.NamespaceId != D) continue;
                switch (child.LocalName) {
                    case "r":
                    case "fld":
                        builder.Append(child.ChildText(D, "t") ?? string.Empty);
                        break;
                    case "br":
                        builder.AppendLine();
                        break;
                }
            }
            return builder.ToString();
        }
    }
}
