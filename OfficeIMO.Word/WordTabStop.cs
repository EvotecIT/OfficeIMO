using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Represents a tab stop within a <see cref="WordParagraph"/>.</summary>
    public class WordTabStop : IEquatable<WordTabStop> {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordParagraph _paragraph;
        private OfficeXmlNode _tabStop;
        private OfficeXmlNode _tabs;
        private string? _position;
        private int _tabIndex;

        private OfficeXmlNode TabStop {
            get {
                if (_tabs.IsNone) return _tabStop;
                OfficeXmlNode tabs = _paragraph.TabStopCollection;
                if (tabs == _tabs) return _tabStop;
                int index = 0;
                foreach (OfficeXmlNode tab in tabs.Children(W, "tab")) {
                    if (index++ != _tabIndex) continue;
                    if (tab.Attribute(W, "pos") != _position) break;
                    _tabs = tabs;
                    return _tabStop = tab;
                }
                throw new InvalidOperationException("Tab stop is no longer present in the paragraph.");
            }
        }

        /// <summary>Gets or sets the alignment type for the tab stop.</summary>
        public WordTabAlignment Alignment {
            get {
                string? token = TabStop.Attribute(W, "val");
                if (token == null) return WordTabAlignment.Left;
                if (WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTabAlignment value)) return value;
                throw new FormatException($"Invalid Word tab alignment '{token}'.");
            }
            set => SetAttribute("val", value.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the leader character displayed before the tab stop.</summary>
        public WordTabLeader Leader {
            get {
                string? token = TabStop.Attribute(W, "leader");
                if (token == null) return WordTabLeader.None;
                if (WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordTabLeader value)) return value;
                throw new FormatException($"Invalid Word tab leader '{token}'.");
            }
            set => SetAttribute("leader", value.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the position of the tab stop as a signed physical length.</summary>
        /// <remarks>Lengths round to signed Int32 twips. Midpoint ties round away from zero. An unset native position reads as zero.</remarks>
        public OfficeLength Position {
            get {
                string? position = TabStop.Attribute(W, "pos");
                return position == null ? OfficeLength.Zero : OfficeLength.Emus(int.Parse(position, CultureInfo.InvariantCulture) * 635L);
            }
            set => SetAttribute("pos", checked((int)value.ToTwips()).ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>Initializes a detached tab stop for the specified paragraph.</summary>
        /// <param name="wordParagraph">The paragraph to which this tab stop belongs.</param>
        public WordTabStop(WordParagraph wordParagraph)
            : this(wordParagraph, OfficeXmlNode.None.CreateElement(W, "tab")) {
        }

        internal WordTabStop(WordParagraph wordParagraph, OfficeXmlNode tab) {
            _paragraph = wordParagraph;
            RememberTab(tab);
        }

        internal WordTabStop AddTab(OfficeLength position, WordTabAlignment alignment, WordTabLeader leader) {
            int nativePosition = checked((int)position.ToTwips());
            string alignmentToken = alignment.ToOpenXmlToken();
            string leaderToken = leader.ToOpenXmlToken();
            OfficeXmlNode tabs = _paragraph.EditTabStopCollection();
            OfficeXmlNode tab = tabs.CreateElement(W, "tab");
            tab.SetAttribute(W, "val", alignmentToken);
            tab.SetAttribute(W, "leader", leaderToken);
            tab.SetAttribute(W, "pos", nativePosition.ToString(CultureInfo.InvariantCulture));
            RememberTab(WordParagraph.InsertBeforeTerminalExtension(tabs, tab));
            return this;
        }

        private void RememberTab(OfficeXmlNode tab) {
            _tabStop = tab;
            _tabs = tab.Parent;
            _position = tab.Attribute(W, "pos");
            _tabIndex = 0;
            foreach (OfficeXmlNode sibling in _tabs.Children(W, "tab")) {
                if (sibling == tab) break;
                _tabIndex++;
            }
        }

        internal static WordTabStop FromDetachedCopy(WordParagraph paragraph, OfficeXmlNode source) {
            OfficeXmlNode copy = source.Clone();
            if (copy.Attribute(W, "val") is string alignmentToken &&
                !WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(alignmentToken, out WordTabAlignment _))
                copy.SetAttribute(W, "val", null);
            if (copy.Attribute(W, "leader") is string leaderToken &&
                !WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(leaderToken, out WordTabLeader _))
                copy.SetAttribute(W, "leader", null);
            return new WordTabStop(paragraph, copy);
        }

        private void SetAttribute(string name, string value) {
            OfficeXmlNode tab = TabStop;
            _paragraph.MarkInlineEdit(tab);
            tab.SetAttribute(W, name, value);
            if (name == "pos") _position = value;
        }

        /// <summary>
        /// Determines whether the specified <see cref="WordTabStop"/> is equal to the current instance.
        /// </summary>
        /// <param name="other">The tab stop to compare with the current instance.</param>
        /// <returns><c>true</c> if the tab stops have the same alignment, leader and position; otherwise, <c>false</c>.</returns>
        public bool Equals(WordTabStop? other) {
            if (other is null) return false;
            return Alignment == other.Alignment && Leader == other.Leader && Position == other.Position;
        }

        /// <summary>
        /// Determines whether the specified object is equal to the current instance.
        /// </summary>
        /// <param name="obj">The object to compare with the current instance.</param>
        /// <returns><c>true</c> if the objects are equal; otherwise, <c>false</c>.</returns>
        public override bool Equals(object? obj) {
            return obj is WordTabStop other && Equals(other);
        }

        /// <summary>
        /// Returns a hash code for this instance.
        /// </summary>
        /// <returns>A hash code for the current object.</returns>
        public override int GetHashCode() {
            unchecked {
                int hash = 17;
                hash = hash * 31 + Alignment.GetHashCode();
                hash = hash * 31 + Leader.GetHashCode();
                hash = hash * 31 + Position.GetHashCode();
                return hash;
            }
        }
    }
}
