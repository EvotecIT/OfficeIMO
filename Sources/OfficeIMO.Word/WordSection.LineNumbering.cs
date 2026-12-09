using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Word {
    /// <summary>When line numbers start again in a section.</summary>
    public enum WordLineNumberRestart {
        /// <summary>On every page.</summary>
        NewPage,
        /// <summary>At the start of the section.</summary>
        NewSection,
        /// <summary>Numbers continue from the previous section.</summary>
        Continuous
    }

    /// <summary>How text is aligned vertically between a section's top and bottom margins.</summary>
    public enum WordSectionVerticalAlignment {
        /// <summary>Text starts at the top margin.</summary>
        Top,
        /// <summary>Text is centred between the margins.</summary>
        Center,
        /// <summary>Paragraphs are spread evenly between the margins.</summary>
        Justified,
        /// <summary>Text ends at the bottom margin.</summary>
        Bottom
    }

    /// <summary>The line numbering of a section, shown in the margin. Get it from <see cref="WordSection.LineNumbering"/>.</summary>
    public sealed class WordLineNumbering {
        private const int W = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.WordprocessingML;
        private readonly WordSection _section;

        internal WordLineNumbering(WordSection section) => _section = section;

        private OfficeXmlNode Value => WordSection.FindSectionChild(_section.SectionNode, "lnNumType");

        /// <summary>Whether the section numbers its lines. Turning it off removes the other settings too.</summary>
        public bool Enabled {
            get => Value.Exists;
            set {
                if (value) {
                    if (Value.IsNone) _section.EnsureSectionChild("lnNumType").SetAttribute(W, "countBy", "1");
                    return;
                }
                OfficeXmlNode existing = WordSection.FindSectionChild(_section.EditSectionNode(), "lnNumType");
                if (existing.Exists) existing.Remove();
            }
        }

        /// <summary>Which line numbers are shown: 1 shows every number, 5 shows every fifth. Setting it turns numbering on.</summary>
        public int CountBy {
            get => int.TryParse(Value.Attribute(W, "countBy"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) && count > 0 ? count : 1;
            set {
                if (value < 1 || value > 100) throw new ArgumentOutOfRangeException(nameof(value), value, "Line numbers are shown every 1 to 100 lines.");
                Edit().SetAttribute(W, "countBy", value.ToString(CultureInfo.InvariantCulture));
            }
        }

        /// <summary>The first line number; 1 when not set. Setting it turns numbering on.</summary>
        public int Start {
            get => int.TryParse(Value.Attribute(W, "start"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) ? start + 1 : 1;
            set {
                if (value < 1) throw new ArgumentOutOfRangeException(nameof(value), value, "Line numbers start at 1 or more.");
                // The stored value is the number before the first line.
                Edit().SetAttribute(W, "start", value == 1 ? null : (value - 1).ToString(CultureInfo.InvariantCulture));
            }
        }

        /// <summary>The distance between the numbers and the text, or null for Word's automatic distance. Setting it turns numbering on.</summary>
        public OfficeLength? Distance {
            get => int.TryParse(Value.Attribute(W, "distance"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips)
                ? OfficeLength.Points(twips / 20D) : null;
            set => Edit().SetAttribute(W, "distance", value == null ? null : checked((int)value.Value.ToTwips()).ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>When numbering starts again. Setting it turns numbering on.</summary>
        public WordLineNumberRestart Restart {
            get => Value.Attribute(W, "restart") switch {
                "newSection" => WordLineNumberRestart.NewSection,
                "continuous" => WordLineNumberRestart.Continuous,
                _ => WordLineNumberRestart.NewPage
            };
            set => Edit().SetAttribute(W, "restart", value switch {
                WordLineNumberRestart.NewPage => null,
                WordLineNumberRestart.NewSection => "newSection",
                WordLineNumberRestart.Continuous => "continuous",
                _ => throw new ArgumentOutOfRangeException(nameof(value), value, null)
            });
        }

        private OfficeXmlNode Edit() {
            OfficeXmlNode numbering = _section.EnsureSectionChild("lnNumType");
            if (numbering.Attribute(W, "countBy") == null) numbering.SetAttribute(W, "countBy", "1");
            return numbering;
        }
    }

    public partial class WordSection {
        /// <summary>The section's line numbering.</summary>
        public WordLineNumbering LineNumbering => _lineNumbering ??= new WordLineNumbering(this);

        private WordLineNumbering? _lineNumbering;

        /// <summary>How the section's text is aligned vertically between its top and bottom margins.</summary>
        public WordSectionVerticalAlignment VerticalAlignment {
            get => FindSectionChild(SectionNode, "vAlign").Attribute(SectionNamespace, "val") switch {
                "center" => WordSectionVerticalAlignment.Center,
                "both" => WordSectionVerticalAlignment.Justified,
                "bottom" => WordSectionVerticalAlignment.Bottom,
                _ => WordSectionVerticalAlignment.Top
            };
            set {
                if (value == WordSectionVerticalAlignment.Top) {
                    OfficeXmlNode existing = FindSectionChild(EditSectionNode(), "vAlign");
                    if (existing.Exists) existing.Remove();
                    return;
                }
                EnsureSectionChild("vAlign").SetAttribute(SectionNamespace, "val", value switch {
                    WordSectionVerticalAlignment.Center => "center",
                    WordSectionVerticalAlignment.Justified => "both",
                    WordSectionVerticalAlignment.Bottom => "bottom",
                    _ => throw new ArgumentOutOfRangeException(nameof(value), value, null)
                });
            }
        }
    }
}
