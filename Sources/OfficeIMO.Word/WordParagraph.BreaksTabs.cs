using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Gets the break in this run if it is a page break.</summary>
        public WordBreak? PageBreak => Break is { BreakType: WordBreakType.Page } pageBreak ? pageBreak : null;

        /// <summary>Gets the first visible break in this run.</summary>
        public WordBreak? Break {
            get {
                OfficeXmlNode run = InlineRunNode;
                if (run.IsNone) return null;
                OfficeXmlNode selected = FindInlineBreak(run);
                return selected.IsNone ? null : new WordBreak(this, run, selected);
            }
        }

        /// <summary>Gets the first tab character in this run.</summary>
        public WordTabChar? Tab {
            get {
                OfficeXmlNode run = InlineRunNode;
                OfficeXmlNode tab = run.Child(W, "tab");
                return tab.IsNone ? null : new WordTabChar(this, run, tab);
            }
        }

        /// <summary>Gets a value indicating whether this run contains a tab character.</summary>
        public bool IsTab => Tab is not null;

        /// <summary>Gets all tab stops defined on the paragraph.</summary>
        public IReadOnlyList<WordTabStop> TabStops {
            get {
                var result = new List<WordTabStop>();
                OfficeXmlNode tabs = TabStopCollection;
                foreach (OfficeXmlNode stop in tabs.Children(W, "tab")) result.Add(new WordTabStop(this, stop));
                return result;
            }
        }

        internal OfficeXmlNode TabStopCollection => ParagraphPropertiesNode.Child(W, "tabs");

        internal OfficeXmlNode EditTabStopCollection() =>
            EditParagraphProperties().GetOrAddChild(W, "tabs", WPPrView.Order);

        private WordParagraph AppendInlineRun(string name, string? type, bool inheritParent) {
            OfficeXmlNode paragraph = EditParagraphForField();
            OfficeXmlNode run = paragraph.CreateElement(W, "r");
            OfficeXmlNode element = run.CreateElement(W, name);
            if (type != null) element.SetAttribute(W, "type", type);
            run.Append(element);
            run = InsertBeforeTerminalExtension(paragraph, run);
            if (_document.RecordsRevisions) WordRevisionRecorder.MarkInserted(_document, run);
            MarkInlineEdit(run);
            return WrapInlineRun(paragraph, run);
        }
    }
}
