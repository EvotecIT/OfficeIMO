using System.Globalization;
using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private const int WordDefaultTabStopTwips = 720;

        /// <summary>A tab stop, in twips from the text column's start edge.</summary>
        private readonly record struct WordHtmlTabStop(int Position, string Alignment, string Leader);

        /// <summary>
        /// Lays out the tab characters of an exported paragraph. HTML collapses a tab to a space, so each
        /// tab becomes an <c>officeimo-tab</c> element. Where the tab goes to a tab stop, the text before it
        /// and the tab share a box (<c>officeimo-tab-stop</c>) that ends at the stop, the tab fills the rest
        /// of the box (drawing the stop's leader), and the text after it starts there (left), ends there
        /// (right), is centred on it (center) or has its decimal separator there (decimal). A tab that
        /// goes to a default stop advances to the next multiple of the document's default tab width.
        /// The distance from the text column's start edge to where the paragraph's first line starts is
        /// <paramref name="lineStartTwips"/>, and to where its later lines start, as exported, is
        /// <paramref name="continuationLineStartTwips"/>.
        /// </summary>
        private static void LayOutParagraphTabs(IDocument htmlDocument, IElement element, WordParagraph paragraph, WordSection? section,
            int lineStartTwips, int continuationLineStartTwips) {
            if (element.TextContent.IndexOf('\t') < 0) return;

            int defaultTab = paragraph._document.Settings.DefaultTabStop is > 0 and var setting ? setting : WordDefaultTabStopTwips;
            List<List<INode>> segments = SplitAtCharacter(htmlDocument, element.ChildNodes.ToList(), '\t', int.MaxValue);
            List<OfficeXmlNode> tabs = GetParagraphTabElements(paragraph.Node());
            // A line break restarts the tab positions, which the boxes can't follow; tabs keep the default width.
            bool laidOut = tabs.Count == segments.Count - 1 && !paragraph.BiDi && element.QuerySelector("br") == null;
            List<WordHtmlTabStop> stops = laidOut ? GetEffectiveTabStops(paragraph) : new List<WordHtmlTabStop>();
            int rightIndent = paragraph.IndentationAfter is OfficeLength after ? checked((int)after.ToTwips()) : 0;
            int textWidth = GetTextColumnWidthTwips(section);
            double fontSizePoints = (paragraph.GetRuns().FirstOrDefault() ?? paragraph).EffectiveFormatting.FontSize?.ToPoints() ?? 11D;

            var output = new List<INode>();
            List<INode> paragraphOutput = output;
            // Lines a positional tab starts, each with the content that follows it.
            var lineBoxes = new List<(IElement Line, List<INode> Content)>();
            List<INode> pending = segments[0];
            int anchor = lineStartTwips;
            for (int index = 1; index < segments.Count; index++) {
                List<INode> following = segments[index];
                // Word goes to the first stop past where the text before the tab ends. Its width is not known
                // here, so a lower bound picks the stop: content that surely runs past a stop goes to a later one.
                int contentEnd = anchor + EstimateMinimumWidthTwips(pending, fontSizePoints);
                bool positional = laidOut && tabs[index - 1].IsW("ptab");
                WordHtmlTabStop? stop = laidOut ? ResolveTabStop(tabs[index - 1], stops, contentEnd, textWidth, continuationLineStartTwips, rightIndent) : null;
                // A positional tab goes to its place even when the line is already there (a box of no width).
                if (stop is not { } target || (!positional && target.Position <= anchor)) {
                    // The text before a default tab has no known width, so later stops can't be placed either.
                    laidOut = false;
                    output.AddRange(pending);
                    output.Add(CreateDefaultTab(htmlDocument, defaultTab));
                    pending = following;
                    continue;
                }

                IElement box = htmlDocument.CreateElement("span");
                box.SetAttribute("class", HtmlWordRoundTripMarkers.TabStopClass);
                box.SetAttribute(HtmlWordRoundTripMarkers.TabAlignmentAttribute, target.Alignment);
                box.SetAttribute(HtmlWordRoundTripMarkers.TabPositionAttribute, target.Position.ToString(CultureInfo.InvariantCulture));
                if (target.Leader != "none") box.SetAttribute(HtmlWordRoundTripMarkers.TabLeaderAttribute, target.Leader);
                if (positional && target.Position < contentEnd) {
                    // A positional tab behind where the line has got to goes to its place on the next line
                    // (ECMA-376 17.3.3.23). The rest of the paragraph continues in a line box that starts a new line
                    // where the paragraph's later lines start, and the tab box reaches from there to the place. Each
                    // such line follows the one before it in the paragraph instead of sitting inside it.
                    output.AddRange(pending);
                    IElement line = htmlDocument.CreateElement("span");
                    line.SetAttribute("class", HtmlWordRoundTripMarkers.TabLineClass);
                    line.SetAttribute("style", "display:flex;align-items:baseline;text-indent:0");
                    paragraphOutput.Add(line);
                    output = new List<INode>();
                    lineBoxes.Add((line, output));
                    anchor = continuationLineStartTwips;
                    pending = new List<INode>();
                }
                // The boxes and lines here are flex containers, whose items are blocks that would each repeat an inherited
                // first-line indent, so they reset it; the paragraph's own first line keeps it.
                box.SetAttribute("style", "display:inline-flex;align-items:baseline;text-indent:0;min-width:" +
                    FormatTabPoints(Math.Max(0, target.Position - anchor)));
                AppendFlowing(htmlDocument, box, pending);
                box.AppendChild(CreateTabFiller(htmlDocument, target.Leader));
                output.Add(box);
                anchor = Math.Max(anchor, target.Position);
                pending = new List<INode>();

                switch (target.Alignment) {
                    case "right":
                        AppendFlowing(htmlDocument, box, following);
                        break;
                    case "decimal":
                        List<List<INode>> parts = SplitAtDecimalSeparator(htmlDocument, following);
                        AppendFlowing(htmlDocument, box, parts[0]);
                        if (parts.Count > 1) pending = parts[1];
                        break;
                    case "center":
                        // The text starts at the stop and is drawn back by half its own width, so it is centred on
                        // the stop. It keeps its full width in the line, so a box that follows starts after the
                        // text's right edge and its leader never runs under the text.
                        IElement centred = htmlDocument.CreateElement("span");
                        centred.SetAttribute("style", "display:inline-block;width:max-content;text-indent:0;transform:translateX(-50%)");
                        foreach (INode node in following) centred.AppendChild(node);
                        pending = new List<INode> { centred };
                        break;
                    default:
                        pending = following;
                        break;
                }
            }
            output.AddRange(pending);
            foreach ((IElement line, List<INode> content) in lineBoxes) {
                AppendFlowing(htmlDocument, line, content);
            }

            while (element.FirstChild != null) element.RemoveChild(element.FirstChild);
            foreach (INode node in paragraphOutput) element.AppendChild(node);
        }

        /// <summary>
        /// Appends inline content to a flex container. Each run of content between tab boxes and tabs goes into one
        /// span, so it stays in normal inline flow: a flex container drops a child that is only white space, which
        /// would lose the space between two formatted runs.
        /// </summary>
        private static void AppendFlowing(IDocument htmlDocument, IElement container, List<INode> nodes) {
            var run = new List<INode>();
            foreach (INode node in nodes) {
                if (node is IElement element && (element.ClassList.Contains(HtmlWordRoundTripMarkers.TabStopClass) ||
                    element.ClassList.Contains(HtmlWordRoundTripMarkers.TabClass))) {
                    Flush();
                    container.AppendChild(node);
                } else {
                    run.Add(node);
                }
            }
            Flush();

            void Flush() {
                if (run.Count == 1 && !(run[0] is IText text && string.IsNullOrWhiteSpace(text.Data))) {
                    container.AppendChild(run[0]);
                } else if (run.Count > 0) {
                    IElement flow = htmlDocument.CreateElement("span");
                    foreach (INode node in run) flow.AppendChild(node);
                    container.AppendChild(flow);
                }
                run.Clear();
            }
        }

        private static IElement CreateDefaultTab(IDocument htmlDocument, int defaultTab) {
            IElement tab = htmlDocument.CreateElement("span");
            tab.SetAttribute("class", HtmlWordRoundTripMarkers.TabClass);
            // Tab stops of a preformatted tab count from the start of the line, as Word's default stops do from the margin.
            tab.SetAttribute("style", "white-space:pre;tab-size:" + FormatTabPoints(defaultTab));
            tab.TextContent = "\t";
            return tab;
        }

        private static IElement CreateTabFiller(IDocument htmlDocument, string leader) {
            IElement filler = htmlDocument.CreateElement("span");
            filler.SetAttribute("class", HtmlWordRoundTripMarkers.TabClass);
            string? line = leader switch {
                "dot" => "1pt dotted",
                "middleDot" => "1pt dotted",
                "hyphen" => "1pt dashed",
                "underscore" => "1pt solid",
                "heavy" => "2pt solid",
                _ => null
            };
            filler.SetAttribute("style", line == null
                ? "flex:1 0 auto"
                // The line sits near the baseline; a middle dot sits half way up the text.
                : "flex:1 0 auto;align-self:flex-end;margin:0 .15em " + (leader == "middleDot" ? ".45em" : ".25em") + ";border-bottom:" + line);
            return filler;
        }

        // A width no ordinary text is narrower than: the narrowest letters and a space are about a quarter of an em.
        private const double MinimumCharacterWidthEm = 0.25D;

        /// <summary>
        /// A lower bound of the width of inline content, in twips: pictures at their exported width and text at a
        /// quarter of an em a character.
        /// </summary>
        private static int EstimateMinimumWidthTwips(IEnumerable<INode> nodes, double fontSizePoints) {
            double twips = 0D;
            foreach (INode node in nodes) Measure(node);
            return (int)Math.Min(int.MaxValue / 2D, twips);

            void Measure(INode node) {
                if (node is IText text) {
                    twips += text.Data.Length * fontSizePoints * MinimumCharacterWidthEm * 20D;
                } else if (node is IElement element) {
                    if (element.LocalName is "img" or "svg") {
                        // Pictures carry their width in CSS pixels, 15 twips each.
                        if (double.TryParse(element.GetAttribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out double pixels) && pixels > 0) {
                            twips += pixels * 15D;
                        }
                        return;
                    }
                    foreach (INode child in element.ChildNodes) Measure(child);
                }
            }
        }

        private static string FormatTabPoints(int twips) =>
            (twips / 20D).ToString("0.##", CultureInfo.InvariantCulture) + "pt";

        private static int GetTextColumnWidthTwips(WordSection? section) {
            double pageWidth = section?.PageSetup.Size.Width?.ToPoints() ?? 612D;
            double margins = (section?.PageSetup.Margins.Left?.ToPoints() ?? 72D) + (section?.PageSetup.Margins.Right?.ToPoints() ?? 72D);
            return Math.Max(0, (int)Math.Round((pageWidth - margins) * 20D));
        }

        /// <summary>
        /// The stop a tab goes to: a positional tab's own place, else the first stop past <paramref name="anchor"/>.
        /// A positional tab relative to the indents goes to the left indent, the right indent, or half way between the
        /// left indent and the right margin, as Word places it.
        /// </summary>
        private static WordHtmlTabStop? ResolveTabStop(OfficeXmlNode tab, List<WordHtmlTabStop> stops, int anchor, int textWidth,
            int leftIndent, int rightIndent) {
            if (tab.IsW("ptab")) {
                string alignment = tab.WAttr("alignment") ?? "left";
                bool fromIndent = tab.WAttr("relativeTo") == "indent";
                int position = alignment switch {
                    "center" => fromIndent ? (textWidth + leftIndent) / 2 : textWidth / 2,
                    "right" => fromIndent ? textWidth - rightIndent : textWidth,
                    _ => fromIndent ? leftIndent : 0
                };
                return new WordHtmlTabStop(position, alignment is "center" or "right" ? alignment : "left", tab.WAttr("leader") ?? "none");
            }
            foreach (WordHtmlTabStop stop in stops) {
                if (stop.Position > anchor) return stop;
            }
            return null;
        }

        /// <summary>The tab characters of the paragraph's visible text, in order.</summary>
        private static List<OfficeXmlNode> GetParagraphTabElements(OfficeXmlNode paragraph) {
            var tabs = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode element in paragraph.DescendantElements()) {
                if (!(element.IsW("tab") || element.IsW("ptab")) || !element.IsModelElement()) continue;
                if (element.IsW("tab") && !element.Parent.IsW("r")) continue;
                if (element.Ancestors().Any(ancestor => ancestor.IsW("del") || ancestor.IsW("moveFrom"))) continue;
                tabs.Add(element);
            }
            return tabs;
        }

        /// <summary>
        /// The paragraph's tab stops from the document defaults, its style and what that style is based on,
        /// and its own properties, in that order; a cleared stop removes an inherited one at its position.
        /// Bar tabs draw a line and don't stop a tab, so they are left out.
        /// </summary>
        private static List<WordHtmlTabStop> GetEffectiveTabStops(WordParagraph paragraph) {
            WordStyleCatalog catalog = WordStyleCatalog.For(paragraph._document);
            OfficeXmlNode node = paragraph.Node();
            var sources = new List<OfficeXmlNode> { catalog.DocumentDefaultsNode.WChild("pPrDefault").WChild("pPr") };
            string? styleId = node.WChild("pPr").WChild("pStyle").WVal();
            sources.AddRange(catalog.StyleChainNodes(styleId, "paragraph").Reverse().Select(_ => _.WChild("pPr")));
            sources.Add(node.WChild("pPr"));

            var stops = new SortedDictionary<int, WordHtmlTabStop>();
            foreach (OfficeXmlNode properties in sources) {
                foreach (OfficeXmlNode tab in properties.WChild("tabs").ModelChildren("tab")) {
                    if (!int.TryParse(tab.WAttr("pos"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int position)) continue;
                    string alignment = tab.WVal() ?? "left";
                    if (alignment == "clear") {
                        stops.Remove(position);
                        continue;
                    }
                    alignment = alignment switch {
                        "right" or "end" => "right",
                        "center" => "center",
                        "decimal" => "decimal",
                        "bar" => "bar",
                        _ => "left"
                    };
                    if (alignment == "bar") continue;
                    stops[position] = new WordHtmlTabStop(position, alignment, tab.WAttr("leader") ?? "none");
                }
            }
            // Word also stops a tab at the left indent of a paragraph with a hanging indent.
            if (paragraph.IndentationHanging is OfficeLength hanging && hanging > OfficeLength.Zero &&
                paragraph._document.CompatibilitySettings.UsesIndentAsHangingTabStop) {
                int left = paragraph.IndentationBefore is OfficeLength before ? checked((int)before.ToTwips()) : 0;
                if (!stops.ContainsKey(left)) stops[left] = new WordHtmlTabStop(left, "left", "none");
            }
            return stops.Values.ToList();
        }

        private static List<List<INode>> SplitAtDecimalSeparator(IDocument htmlDocument, List<INode> nodes) {
            string text = string.Concat(nodes.Select(_ => _.TextContent));
            char separator = CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator.FirstOrDefault();
            if (separator == default || text.IndexOf(separator) < 0) separator = text.IndexOf('.') >= 0 ? '.' : ',';
            if (text.IndexOf(separator) < 0) return new List<List<INode>> { nodes };
            // The separator itself stays with the fraction, after the stop, inside the formatting it had.
            List<List<INode>> parts = SplitAtCharacter(htmlDocument, nodes, separator, 1, keepSeparator: true);
            return parts;
        }

        /// <summary>
        /// Splits inline content at a character, at most <paramref name="maximumSplits"/> times, dropping the
        /// character unless <paramref name="keepSeparator"/> starts the next part with it. An element the split crosses
        /// continues in the next part as a copy without its id.
        /// </summary>
        private static List<List<INode>> SplitAtCharacter(IDocument htmlDocument, IReadOnlyList<INode> nodes, char separator, int maximumSplits, bool keepSeparator = false) {
            var parts = new List<List<INode>> { new() };
            var originals = new List<IElement>();
            var copies = new List<IElement>();
            var splitCopies = new HashSet<IElement>();
            int splits = 0;

            void Add(INode node) {
                if (copies.Count == 0) parts[parts.Count - 1].Add(node);
                else copies[copies.Count - 1].AppendChild(node);
            }

            IElement Copy(IElement original, bool continuation) {
                var copy = (IElement)original.Clone(false);
                if (continuation) copy.RemoveAttribute("id");
                splitCopies.Add(copy);
                return copy;
            }

            void StartPart() {
                parts.Add(new List<INode>());
                var openOriginals = originals.ToList();
                copies.Clear();
                foreach (IElement original in openOriginals) {
                    IElement copy = Copy(original, continuation: true);
                    Add(copy);
                    copies.Add(copy);
                }
            }

            void Visit(INode node) {
                if (splits >= maximumSplits || node.TextContent.IndexOf(separator) < 0) {
                    Add(node.Clone(true));
                    return;
                }
                if (node is IText text) {
                    string[] pieces = text.Data.Split(separator);
                    for (int index = 0; index < pieces.Length; index++) {
                        if (index > 0) {
                            if (splits >= maximumSplits) {
                                Add(htmlDocument.CreateTextNode(separator + string.Join(separator.ToString(), pieces, index, pieces.Length - index)));
                                return;
                            }
                            splits++;
                            StartPart();
                            if (keepSeparator) Add(htmlDocument.CreateTextNode(separator.ToString()));
                        }
                        if (pieces[index].Length > 0) Add(htmlDocument.CreateTextNode(pieces[index]));
                    }
                    return;
                }
                if (node is IElement element) {
                    IElement copy = Copy(element, continuation: false);
                    Add(copy);
                    originals.Add(element);
                    copies.Add(copy);
                    foreach (INode child in element.ChildNodes.ToList()) Visit(child);
                    originals.RemoveAt(originals.Count - 1);
                    copies.RemoveAt(copies.Count - 1);
                    return;
                }
                Add(node.Clone(true));
            }

            foreach (INode node in nodes) Visit(node);
            foreach (List<INode> part in parts) part.RemoveAll(RemoveEmptyCopies);
            return parts;

            // A copy left with nothing in it, at a split's edge, is dropped.
            bool RemoveEmptyCopies(INode node) {
                if (node is not IElement element || !splitCopies.Contains(element)) return false;
                foreach (INode child in element.ChildNodes.ToList()) {
                    if (RemoveEmptyCopies(child)) element.RemoveChild(child);
                }
                return element.ChildNodes.Length == 0 && !element.HasAttribute("id");
            }
        }
    }
}
