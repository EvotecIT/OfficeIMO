using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>Kind of authored inline node in a DrawingML paragraph.</summary>
    public enum PowerPointParagraphInlineKind {
        /// <summary>A normal formatted text run.</summary>
        Run,
        /// <summary>An explicit line break.</summary>
        LineBreak,
        /// <summary>A dynamic DrawingML text field.</summary>
        Field
    }

    /// <summary>An ordered typed inline node from a PowerPoint paragraph.</summary>
    public sealed class PowerPointParagraphInline {
        internal PowerPointParagraphInline(PowerPointTextRun run) {
            Kind = PowerPointParagraphInlineKind.Run;
            Run = run;
            _text = run.Text;
        }

        internal PowerPointParagraphInline(PowerPointParagraphInlineKind kind, string text,
            string? fieldId = null, string? fieldType = null, PowerPointTextRun? run = null) {
            Kind = kind;
            _text = text;
            FieldId = fieldId;
            FieldType = fieldType;
            Run = run;
        }

        /// <summary>Whether the node is an equation, which only <see cref="PowerPointParagraph.ShownInlineNodes"/> lists.</summary>
        internal bool IsEquation => Kind == PowerPointParagraphInlineKind.Run && Run == null;

        /// <summary>Node kind.</summary>
        public PowerPointParagraphInlineKind Kind { get; }
        /// <summary>Displayed text contributed by the node; a line break contributes a newline.</summary>
        public string Text => Run?.Text ?? _text;
        private readonly string _text;
        /// <summary>Formatted text properties for a normal run or dynamic field.</summary>
        public PowerPointTextRun? Run { get; }
        /// <summary>DrawingML field identifier when <see cref="Kind"/> is <see cref="PowerPointParagraphInlineKind.Field"/>.</summary>
        public string? FieldId { get; }
        /// <summary>DrawingML field type when <see cref="Kind"/> is <see cref="PowerPointParagraphInlineKind.Field"/>.</summary>
        public string? FieldType { get; }
    }

    public partial class PowerPointParagraph {
        /// <summary>
        /// Gets normal runs, explicit line breaks, and dynamic fields in authored paragraph order.
        /// </summary>
        public IReadOnlyList<PowerPointParagraphInline> InlineNodes => ReadInlineNodes(equations: false);

        /// <summary><see cref="InlineNodes"/> and, at their place, the paragraph's equations as text, for exports that have
        /// no equation of their own.</summary>
        internal IReadOnlyList<PowerPointParagraphInline> ShownInlineNodes => ReadInlineNodes(equations: true);

        private IReadOnlyList<PowerPointParagraphInline> ReadInlineNodes(bool equations) {
            var result = new List<PowerPointParagraphInline>();
            foreach (OfficeXmlNode child in Element.Children()) {
                if (equations && PowerPointEquationText.IsEquation(child)) {
                    result.Add(new PowerPointParagraphInline(PowerPointParagraphInlineKind.Run, PowerPointEquationText.Read(child)));
                }
                if (child.NamespaceId != OfficeXmlNamespaces.DrawingML) continue;
                switch (child.LocalName) {
                    case "r":
                        result.Add(new PowerPointParagraphInline(RunFor(child)));
                        break;
                    case "br":
                        result.Add(new PowerPointParagraphInline(PowerPointParagraphInlineKind.LineBreak, Environment.NewLine));
                        break;
                    case "fld":
                        result.Add(new PowerPointParagraphInline(
                            PowerPointParagraphInlineKind.Field,
                            child.ChildText(OfficeXmlNamespaces.DrawingML, "t") ?? child.InnerText,
                            child.Attribute("id"),
                            child.Attribute("type"),
                            RunFor(child)));
                        break;
                }
            }
            return result;
        }

        /// <summary>Adds an explicit DrawingML line break in paragraph order.</summary>
        public PowerPointParagraph AddLineBreak() {
            OfficeXmlNode paragraph = Element;
            paragraph.InsertBefore(paragraph.CreateElement(OfficeXmlNamespaces.DrawingML, "br"), paragraph.Child(OfficeXmlNamespaces.DrawingML, "endParaRPr"));
            MarkEdited();
            return this;
        }

        /// <summary>Adds a dynamic DrawingML field, such as a slide number or date, and returns its run for formatting.</summary>
        /// <param name="type">The field type, for example <c>slidenum</c> or <c>datetime1</c>.</param>
        /// <param name="displayText">The text shown until the application updates the field, or null for none.</param>
        /// <param name="fieldId">The field identifier, or null for a new one.</param>
        public PowerPointTextRun AddField(string type, string? displayText = null, string? fieldId = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(type);
            OfficeXmlNode paragraph = Element;
            OfficeXmlNode field = paragraph.CreateElement(OfficeXmlNamespaces.DrawingML, "fld");
            field.SetAttribute("id", string.IsNullOrWhiteSpace(fieldId) ? Guid.NewGuid().ToString("B").ToUpperInvariant() : fieldId);
            field.SetAttribute("type", type);
            field.Append(field.CreateElement(OfficeXmlNamespaces.DrawingML, "t")).SetInnerText(PowerPointTextContent.ToSingleLine(displayText ?? string.Empty));
            field = paragraph.InsertBefore(field, paragraph.Child(OfficeXmlNamespaces.DrawingML, "endParaRPr"));
            MarkEdited();
            return RunFor(field);
        }
    }
}
