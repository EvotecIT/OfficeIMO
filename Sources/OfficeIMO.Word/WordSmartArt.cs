using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a SmartArt diagram in a <see cref="WordDocument"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class WordSmartArt : WordElement {
        private const int Wp = OfficeXmlNamespaces.WordprocessingDrawing;
        private const int A = OfficeXmlNamespaces.DrawingML;
        private const int Dgm = OfficeXmlNamespaces.Diagram;
        private const int R = OfficeXmlNamespaces.Relationships;
        internal const string DiagramGraphicDataUri = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

        private OfficeXmlNode _drawing;
        internal OfficeXmlNode DrawingNode => _document.ReadRetainedNode(_drawing);
        internal WordDocument Document => _document;
        private readonly WordDocument _document;
        private readonly WordParagraph _paragraph;
        private readonly WordSmartArtType? _type;

        internal WordSmartArt(WordDocument document, WordParagraph paragraph, WordSmartArtType type) {
            _document = document;
            _paragraph = paragraph;
            _type = type;

            InsertSmartArt(type);
        }

        internal WordSmartArt(WordDocument document, WordParagraph paragraph, OfficeXmlNode drawing) {
            _document = document;
            _paragraph = paragraph;
            _drawing = document.TrackRetainedNode(drawing);
            _type = TryDetectType();
        }

        private void InsertSmartArt(WordSmartArtType type) {
            EnsureDiagramWritable();
            WordPartView owner = WordPackageView.PartContaining(_document, _paragraph.ParagraphNode)
                ?? throw new InvalidOperationException("The SmartArt story could not be found.");

            // Relationships belong to the story containing the drawing.
            var (relLayout, relColors, relStyle, relData) = SmartArtBuiltIn.AddParts(owner, type);

            uint drawingId = WordDrawingIdAllocator.Reserve(_document);
            OfficeXmlNode run = _paragraph.VerifyRunNode();
            OfficeXmlNode drawing = run.CreateElement(OfficeXmlNamespaces.WordprocessingML, "drawing");
            OfficeXmlNode inline = drawing.Append(drawing.CreateElement(Wp, "inline"));
            inline.SetAttribute("distT", "0");
            inline.SetAttribute("distB", "0");
            inline.SetAttribute("distL", "0");
            inline.SetAttribute("distR", "0");
            OfficeXmlNode extent = inline.Append(inline.CreateElement(Wp, "extent"));
            extent.SetAttribute("cx", "5486400");
            extent.SetAttribute("cy", "3200400");

            // Match exported templates effect extents for visual parity
            OfficeXmlNode effect = inline.Append(inline.CreateElement(Wp, "effectExtent"));
            effect.SetAttribute("l", type == WordSmartArtType.CustomSmartArt1 ? "38100" : "0");
            effect.SetAttribute("t", "0");
            effect.SetAttribute("r", type == WordSmartArtType.CustomSmartArt1 ? "57150" : "0");
            effect.SetAttribute("b", type == WordSmartArtType.CustomSmartArt2 ? "19050" : "0");

            OfficeXmlNode properties = inline.Append(inline.CreateElement(Wp, "docPr"));
            properties.SetAttribute("id", drawingId.ToString(CultureInfo.InvariantCulture));
            properties.SetAttribute("name", "Diagram 1");
            OfficeXmlNode frame = inline.Append(inline.CreateElement(Wp, "cNvGraphicFramePr"));
            frame.Append(frame.CreateElement(A, "graphicFrameLocks")).SetAttribute("noChangeAspect", "1");
            OfficeXmlNode graphic = inline.Append(inline.CreateElement(A, "graphic"));
            OfficeXmlNode data = graphic.Append(graphic.CreateElement(A, "graphicData"));
            data.SetAttribute("uri", DiagramGraphicDataUri);
            OfficeXmlNode ids = data.Append(data.CreateElement(Dgm, "relIds"));
            ids.SetAttribute(R, "dm", relData);
            ids.SetAttribute(R, "lo", relLayout);
            ids.SetAttribute(R, "qs", relStyle);
            ids.SetAttribute(R, "cs", relColors);

            _drawing = _document.TrackRetainedNode(run.Append(drawing));
        }

        // All SmartArt parts are created in SmartArtBuiltIn.

        /// <summary>
        /// Gets the number of editable node paragraphs in the SmartArt.
        /// Nodes are detected as points that have a text body and no explicit type (not doc/parTrans/sibTrans/pres).
        /// </summary>
        public int NodeCount {
            get {
                var (xdoc, _, paras) = LoadNodeParagraphs();
                return paras.Count;
            }
        }

        /// <summary>
        /// Returns the text of the node at the specified 0-based index.
        /// </summary>
        /// <param name="index">The 0-based position of the SmartArt node whose text should be retrieved.</param>
        /// <returns>The concatenated text content of the targeted node, or an empty string when the node has no text.</returns>
        public string GetNodeText(int index) {
            var (xdoc, ns, paras) = LoadNodeParagraphs();
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, paras.Count);
            var a = ns.a;
            var p = paras[index];
            var text = string.Concat(p.Elements(a + "r").Elements(a + "t").Select(t => (string)t));
            return text ?? string.Empty;
        }

        /// <summary>
        /// Sets the text of the node at the specified 0-based index.
        /// </summary>
        /// <param name="index">The 0-based position of the node.</param>
        /// <param name="text">The replacement text.</param>
        /// <param name="options">Optional formatting for the new text. Without options the node keeps its text formatting.</param>
        public void SetNodeText(int index, string text, WordSmartArtTextOptions? options = null) {
            int? nativeFontSize = options == null ? null : GetSmartArtFontSize(options.FontSize);
            var (xdoc, ns, paras, dataPart) = LoadNodeParagraphsWithPart();
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, paras.Count);
            if (options == null) ReplaceParagraphText(paras[index], ns.a, text);
            else ReplaceParagraphText(paras[index], ns.a, text, options.Bold, options.Italic, options.Underline, WordNativeColor.From(options.Color, _document).Rgb, nativeFontSize);
            SaveDiagramData(dataPart, xdoc);
        }

        /// <summary>
        /// Replaces node texts sequentially starting at index 0.
        /// If more texts are provided than nodes, extras are ignored. If fewer texts are provided, remaining nodes are left unchanged.
        /// </summary>
        /// <param name="texts">The ordered replacement strings to apply to each node in turn.</param>
        /// <param name="options">Optional formatting applied to every replacement. Without options the nodes keep their text formatting.</param>
        public void ReplaceTexts(IEnumerable<string> texts, WordSmartArtTextOptions? options = null) {
            if (options == null) {
                ReplaceTextsCore(texts, ReplaceParagraphText);
                return;
            }
            int? nativeFontSize = GetSmartArtFontSize(options.FontSize);
            string? rgb = WordNativeColor.From(options.Color, _document).Rgb;
            ReplaceTextsCore(texts, (paragraph, drawingNamespace, text) =>
                ReplaceParagraphText(paragraph, drawingNamespace, text, options.Bold, options.Italic, options.Underline, rgb, nativeFontSize));
        }

        private void ReplaceTextsCore(IEnumerable<string> texts, Action<XElement, XNamespace, string> replace) {
            // The enumerable can read or mutate the document before yielding its text.
            string[] pending = texts.Take(NodeCount).ToArray();
            var (xdoc, ns, paras, dataPart) = LoadNodeParagraphsWithPart();
            for (int i = 0; i < Math.Min(pending.Length, paras.Count); i++)
                replace(paras[i], ns.a, pending[i]);
            SaveDiagramData(dataPart, xdoc);
        }

        /// <summary>
        /// Adds a new node (algorithmic layouts only: BasicProcess or Cycle) and sets its text.
        /// </summary>
        /// <param name="text">Node text.</param>
        /// <param name="index">Zero-based position of the new node; null appends it. Following nodes are re-sequenced.</param>
        /// <returns>The attached node, addressed independently of its position.</returns>
        public WordSmartArtNode AddNode(string text, int? index = null) {
            if (index is int position) return InsertNodeAt(position, text);
            if (!CanModifyNodes) throw new NotSupportedException("Adding nodes is supported only for algorithmic layouts (BasicProcess, Cycle). Use formatted templates for exact visual parity with fixed nodes.");
            var (xdoc, ns, paras, dataPart) = LoadNodeParagraphsWithPart();
            var dgm = ns.dgm; var a = ns.a;

            var ptLst = xdoc.Descendants(dgm + "ptLst").FirstOrDefault();
            var cxnLst = xdoc.Descendants(dgm + "cxnLst").FirstOrDefault();
            if (ptLst == null) throw new InvalidOperationException("SmartArt data model missing ptLst.");
            if (cxnLst == null) { cxnLst = new XElement(dgm + "cxnLst"); xdoc.Root?.Add(cxnLst); }

            // Find document node id
            var docPt = xdoc.Descendants(dgm + "pt").FirstOrDefault(p => (string?)p.Attribute("type") == "doc");
            if (docPt == null) throw new InvalidOperationException("Cannot locate document point in SmartArt data model.");
            var docId = (string?)docPt.Attribute("modelId") ?? throw new InvalidOperationException("Document point missing modelId.");
            EnsureEditableNodeIdsAreUnique(GetEditableNodePoints(xdoc, dgm));

            // Create node point
            string newId = "{" + Guid.NewGuid().ToString().ToUpper() + "}";
            var p = new XElement(a + "p", new XElement(a + "endParaRPr",
                new XAttribute("lang", "en-US")));
            // In data model, the text container element is 'dgm:t' (alias of txBody)
            var txBody = new XElement(dgm + "t",
                new XElement(a + "bodyPr"),
                new XElement(a + "lstStyle"),
                p);
            var pt = new XElement(dgm + "pt",
                new XAttribute("modelId", newId),
                new XAttribute("type", "node"),
                new XElement(dgm + "prSet",
                    new XAttribute("phldr", 1),
                    new XAttribute("phldrT", "[Text]")),
                new XElement(dgm + "spPr"),
                txBody);
            ptLst.Add(pt);

            // Determine next position
            List<List<XElement>> existing = GetDocumentChildConnectionGroups(cxnLst, dgm, docId);
            ResequenceDocumentChildConnections(existing);
            uint nextPos = (uint)existing.Count;

            // Create connection
            var cxn = new XElement(dgm + "cxn",
                new XAttribute("modelId", "{" + Guid.NewGuid().ToString().ToUpper() + "}"),
                new XAttribute("srcId", docId),
                new XAttribute("destId", newId),
                new XAttribute("srcOrd", nextPos),
                new XAttribute("destOrd", 0));
            cxnLst.Add(cxn);

            // Set text with formatting preserved default
            ReplaceParagraphText(p, a, text);
            SaveDiagramData(dataPart, xdoc);
            return new WordSmartArtNode(this, newId);
        }

        private WordSmartArtNode InsertNodeAt(int index, string text) {
            if (!CanModifyNodes) throw new NotSupportedException("Inserting nodes is supported only for algorithmic layouts (BasicProcess, Cycle).");
            var (xdoc, ns, paras, dataPart) = LoadNodeParagraphsWithPart();
            var dgm = ns.dgm; var a = ns.a;
            var ptLst = xdoc.Descendants(dgm + "ptLst").FirstOrDefault();
            var cxnLst = xdoc.Descendants(dgm + "cxnLst").FirstOrDefault();
            if (ptLst == null) throw new InvalidOperationException("SmartArt data model missing ptLst.");
            if (cxnLst == null) { cxnLst = new XElement(dgm + "cxnLst"); xdoc.Root?.Add(cxnLst); }
            var docPt = xdoc.Descendants(dgm + "pt").FirstOrDefault(p => (string?)p.Attribute("type") == "doc");
            if (docPt == null) throw new InvalidOperationException("Cannot locate document point in SmartArt data model.");
            var docId = (string?)docPt.Attribute("modelId") ?? throw new InvalidOperationException("Document point missing modelId.");
            EnsureEditableNodeIdsAreUnique(GetEditableNodePoints(xdoc, dgm));

            // Resequence existing srcOrd >= index
            List<List<XElement>> connectionGroups = GetDocumentChildConnectionGroups(cxnLst, dgm, docId);
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(index, connectionGroups.Count);
            for (int groupIndex = 0; groupIndex < connectionGroups.Count; groupIndex++) {
                int order = groupIndex < index ? groupIndex : groupIndex + 1;
                foreach (XElement connection in connectionGroups[groupIndex]) {
                    connection.SetAttributeValue("srcOrd", order);
                }
            }

            // Create new point
            string newId = "{" + Guid.NewGuid().ToString().ToUpper() + "}";
            var p = new XElement(a + "p", new XElement(a + "endParaRPr",
                new XAttribute("lang", "en-US")));
            var txBody = new XElement(dgm + "t",
                new XElement(a + "bodyPr"),
                new XElement(a + "lstStyle"),
                p);
            var pt = new XElement(dgm + "pt",
                new XAttribute("modelId", newId),
                new XAttribute("type", "node"),
                new XElement(dgm + "prSet",
                    new XAttribute("phldr", 1),
                    new XAttribute("phldrT", "[Text]")),
                new XElement(dgm + "spPr"),
                txBody);
            ptLst.Add(pt);

            // Create connection with srcOrd=index
            var cxn = new XElement(dgm + "cxn",
                new XAttribute("modelId", "{" + Guid.NewGuid().ToString().ToUpper() + "}"),
                new XAttribute("srcId", docId),
                new XAttribute("destId", newId),
                new XAttribute("srcOrd", (uint)index),
                new XAttribute("destOrd", 0));
            cxnLst.Add(cxn);

            ReplaceParagraphText(p, a, text);
            SaveDiagramData(dataPart, xdoc);
            return new WordSmartArtNode(this, newId);
        }

        /// <summary>
        /// Removes all nodes (algorithmic layouts only). Diagram remains with no child nodes.
        /// </summary>
        public void ClearNodes() {
            if (!CanModifyNodes) throw new NotSupportedException("Clearing nodes is supported only for algorithmic layouts (BasicProcess, Cycle).");
            var (xdoc, ns, _, dataPart) = LoadNodeParagraphsWithPart();
            var dgm = ns.dgm;
            List<XElement> nodePts = GetEditableNodePoints(xdoc, dgm);
            var removedIds = new HashSet<string>(nodePts
                .Select(point => (string?)point.Attribute("modelId"))
                .Where(id => !string.IsNullOrEmpty(id))
                .Select(id => id!), StringComparer.Ordinal);
            foreach (var pt in nodePts) pt.Remove();
            XElement? cxnLst = xdoc.Descendants(dgm + "cxnLst").FirstOrDefault();
            if (cxnLst != null) {
                var toRemove = cxnLst.Elements(dgm + "cxn")
                    .Where(connection => removedIds.Contains((string?)connection.Attribute("srcId") ?? string.Empty) ||
                                         removedIds.Contains((string?)connection.Attribute("destId") ?? string.Empty))
                    .ToList();
                foreach (var c in toRemove) c.Remove();
            }
            SaveDiagramData(dataPart, xdoc);
        }

        /// <summary>
        /// Removes a node by index (algorithmic layouts only).
        /// </summary>
        public void RemoveNodeAt(int index) {
            if (!CanModifyNodes) throw new NotSupportedException("Removing nodes is supported only for algorithmic layouts (BasicProcess, Cycle).");
            var (xdoc, ns, paras, dataPart) = LoadNodeParagraphsWithPart();
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, paras.Count);
            var dgm = ns.dgm;

            List<XElement> nodePts = GetOrderedEditableNodePoints(xdoc, dgm);
            EnsureEditableNodeIdsAreUnique(nodePts);
            var targetPt = nodePts[index];
            var targetId = (string)targetPt.Attribute("modelId")!;

            // Remove cxn entries
            XElement? cxnLst = xdoc.Descendants(dgm + "cxnLst").FirstOrDefault();
            if (cxnLst != null) {
                var cxn = cxnLst!;
                var toRemove = cxn.Elements(dgm + "cxn")
                    .Where(x => (string?)x.Attribute("destId") == targetId ||
                                (string?)x.Attribute("srcId") == targetId)
                    .ToList();
                foreach (var c in toRemove) c.Remove();
                // Resequence srcOrd for remaining doc->child connections
                XElement? docPt = xdoc.Descendants(dgm + "pt").FirstOrDefault(p => (string?)p.Attribute("type") == "doc");
                var docId = (string?)docPt?.Attribute("modelId");
                if (docId != null) {
                    ResequenceDocumentChildConnections(GetDocumentChildConnectionGroups(cxn, dgm, docId));
                }
            }

            // Remove the point
            targetPt.Remove();
            SaveDiagramData(dataPart, xdoc);
        }

        /// <summary>
        /// Reorders one node inside a supported algorithmic layout by changing its document-child order.
        /// This is a structural SmartArt ordering edit, not a rendered-coordinate move.
        /// </summary>
        public void MoveNode(int fromIndex, int toIndex) {
            if (!CanModifyNodes) throw new NotSupportedException("Reordering nodes is supported only for algorithmic layouts (BasicProcess, Cycle).");
            var (xdoc, ns, paras, dataPart) = LoadNodeParagraphsWithPart();
            ArgumentOutOfRangeException.ThrowIfNegative(fromIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(fromIndex, paras.Count);
            ArgumentOutOfRangeException.ThrowIfNegative(toIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(toIndex, paras.Count);
            if (fromIndex == toIndex) return;

            XNamespace dgm = ns.dgm;
            List<XElement> nodes = GetOrderedEditableNodePoints(xdoc, dgm);
            EnsureEditableNodeIdsAreUnique(nodes);
            XElement moved = nodes[fromIndex];
            nodes.RemoveAt(fromIndex);
            nodes.Insert(toIndex, moved);
            string docId = (string?)xdoc.Descendants(dgm + "pt")
                .FirstOrDefault(point => (string?)point.Attribute("type") == "doc")?
                .Attribute("modelId") ?? throw new InvalidOperationException("Cannot locate document point in SmartArt data model.");
            XElement connections = xdoc.Descendants(dgm + "cxnLst").FirstOrDefault()
                ?? throw new InvalidOperationException("SmartArt data model missing cxnLst.");
            Dictionary<string, List<XElement>> byDestination = GetDocumentChildConnectionGroups(connections, dgm, docId)
                .ToDictionary(group => (string)group[0].Attribute("destId")!, StringComparer.Ordinal);
            for (int index = 0; index < nodes.Count; index++) {
                string id = (string?)nodes[index].Attribute("modelId")
                    ?? throw new InvalidOperationException("SmartArt node is missing modelId.");
                if (!byDestination.TryGetValue(id, out List<XElement>? matchingConnections)) {
                    throw new InvalidOperationException("SmartArt node does not have a document-child connection.");
                }
                foreach (XElement connection in matchingConnections) {
                    connection.SetAttributeValue("srcOrd", index);
                }
            }
            SaveDiagramData(dataPart, xdoc);
        }

        /// <summary>
        /// Indicates whether this SmartArt type supports adding/removing/reordering nodes.
        /// </summary>
        public bool CanModifyNodes => _type == WordSmartArtType.BasicProcess || _type == WordSmartArtType.Cycle;

        internal WordSmartArtType? LayoutType => _type;

        internal static WordSmartArtType LayoutFor(OfficeDiagramKind kind) => kind switch {
            OfficeDiagramKind.Process => WordSmartArtType.BasicProcess,
            OfficeDiagramKind.Hierarchy => WordSmartArtType.Hierarchy,
            OfficeDiagramKind.Cycle => WordSmartArtType.Cycle,
            OfficeDiagramKind.PictureOrgChart => WordSmartArtType.PictureOrgChart,
            OfficeDiagramKind.ContinuousBlockProcess => WordSmartArtType.ContinuousBlockProcess,
            _ => throw new NotSupportedException($"Word has no SmartArt template for the {kind} layout.")
        };

        private (XDocument xdoc, (XNamespace dgm, XNamespace a) ns, List<XElement> paras) LoadNodeParagraphs() {
            var dataPart = GetDiagramDataPart();
            var xdoc = LoadDiagramXDocument(dataPart);
            var dgm = (XNamespace)"http://schemas.openxmlformats.org/drawingml/2006/diagram";
            var a = (XNamespace)"http://schemas.openxmlformats.org/drawingml/2006/main";

            var paras = GetOrderedEditableNodePoints(xdoc, dgm)
                .Select(p => (p.Element(dgm + "t") ?? p.Element(dgm + "txBody"))?.Element(a + "p"))
                .Where(p => p != null)
                .Select(p => p!)
                .ToList();
            return (xdoc, (dgm, a), paras);
        }

        private (XDocument xdoc, (XNamespace dgm, XNamespace a) ns, List<XElement> paras, WordPartView dataPart) LoadNodeParagraphsWithPart() {
            var dataPart = GetDiagramDataPart();
            var xdoc = LoadDiagramXDocument(dataPart);
            var dgm = (XNamespace)"http://schemas.openxmlformats.org/drawingml/2006/diagram";
            var a = (XNamespace)"http://schemas.openxmlformats.org/drawingml/2006/main";

            var paras = GetOrderedEditableNodePoints(xdoc, dgm)
                .Select(p => (p.Element(dgm + "t") ?? p.Element(dgm + "txBody"))?.Element(a + "p"))
                .Where(p => p != null)
                .Select(p => p!)
                .ToList();
            return (xdoc, (dgm, a), paras, dataPart);
        }

        private static List<XElement> GetEditableNodePoints(XDocument xdoc, XNamespace dgm) => xdoc
            .Descendants(dgm + "pt")
            .Where(point => {
                string? type = (string?)point.Attribute("type");
                return (type == null || type == "node") &&
                       (point.Element(dgm + "t") != null || point.Element(dgm + "txBody") != null);
            })
            .ToList();

        private static void EnsureEditableNodeIdsAreUnique(IEnumerable<XElement> nodes) {
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (XElement node in nodes) {
                string? id = (string?)node.Attribute("modelId");
                if (id == null || id.Length == 0 || !ids.Add(id)) {
                    throw new InvalidOperationException("SmartArt node modelId values must be non-empty and unique for structural edits.");
                }
            }
        }

        private static List<List<XElement>> GetDocumentChildConnectionGroups(XElement connections, XNamespace dgm, string docId) => connections
            .Elements(dgm + "cxn")
            .Where(connection => (string?)connection.Attribute("srcId") == docId)
            .Where(connection => !string.IsNullOrEmpty((string?)connection.Attribute("destId")))
            .GroupBy(connection => (string)connection.Attribute("destId")!, StringComparer.Ordinal)
            .OrderBy(group => group.Min(connection => (int?)connection.Attribute("srcOrd") ?? int.MaxValue))
            .Select(group => group.ToList())
            .ToList();

        private static void ResequenceDocumentChildConnections(IReadOnlyList<List<XElement>> connectionGroups) {
            for (int index = 0; index < connectionGroups.Count; index++) {
                foreach (XElement connection in connectionGroups[index]) {
                    connection.SetAttributeValue("srcOrd", index);
                }
            }
        }

        private static List<XElement> GetOrderedEditableNodePoints(XDocument xdoc, XNamespace dgm) {
            List<XElement> nodes = GetEditableNodePoints(xdoc, dgm);
            string? docId = (string?)xdoc.Descendants(dgm + "pt")
                .FirstOrDefault(point => (string?)point.Attribute("type") == "doc")?
                .Attribute("modelId");
            if (string.IsNullOrEmpty(docId)) return nodes;

            var byId = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (XElement node in nodes) {
                string? nodeId = (string?)node.Attribute("modelId");
                if (nodeId == null || nodeId.Length == 0 || byId.ContainsKey(nodeId)) {
                    return nodes;
                }
                byId.Add(nodeId, node);
            }
            List<XElement> ordered = xdoc.Descendants(dgm + "cxn")
                .Where(connection => (string?)connection.Attribute("srcId") == docId)
                .OrderBy(connection => (int?)connection.Attribute("srcOrd") ?? int.MaxValue)
                .Select(connection => (string?)connection.Attribute("destId"))
                .OfType<string>()
                .Distinct(StringComparer.Ordinal)
                .Where(byId.ContainsKey)
                .Select(id => byId[id])
                .ToList();
            return ordered.Count == nodes.Count ? ordered : nodes;
        }

        // DrawingML stores font sizes in hundredths of a point (1 through 4000 points).
        private static int? GetSmartArtFontSize(OfficeLength? fontSize) {
            if (!fontSize.HasValue) return null;
            if (fontSize.Value < OfficeLength.Points(1) || fontSize.Value > OfficeLength.Points(4000))
                throw new ArgumentOutOfRangeException(nameof(fontSize), "SmartArt font size must be between 1 and 4000 points.");
            return checked((int)Math.Round(fontSize.Value.ToPoints() * 100D, MidpointRounding.AwayFromZero));
        }

        private void ReplaceParagraphText(XElement p, XNamespace a, string text) {
            // Remove existing runs; keep endParaRPr if present.
            var endPr = p.Element(a + "endParaRPr");
            p.Elements(a + "r").Remove();
            p.Elements(a + "br").Remove();
            InsertRunsWithBreaks(p, a, text, bold: false, italic: false);
        }

        private void ReplaceParagraphText(XElement p, XNamespace a, string text, bool bold, bool italic) {
            var endPr = p.Element(a + "endParaRPr");
            p.Elements(a + "r").Remove();
            p.Elements(a + "br").Remove();
            InsertRunsWithBreaks(p, a, text, bold, italic);
        }

        private void ReplaceParagraphText(XElement p, XNamespace a, string text, bool bold, bool italic, bool underline, string? rgb, int? fontSize) {
            var endPr = p.Element(a + "endParaRPr");
            p.Elements(a + "r").Remove();
            p.Elements(a + "br").Remove();
            InsertRunsWithBreaks(p, a, text, bold, italic, underline, rgb, fontSize);
        }

        private void InsertRunsWithBreaks(XElement p, XNamespace a, string text, bool bold, bool italic) {
            ClearPlaceholderMark(p, text);
            var lines = (text ?? string.Empty).Split('\n');
            XNamespace xml = XNamespace.Xml;
            for (int i = 0; i < lines.Length; i++) {
                if (i > 0) p.Add(new XElement(a + "br"));
                var rPr = new XElement(a + "rPr");
                if (bold) rPr.SetAttributeValue("b", 1);
                if (italic) rPr.SetAttributeValue("i", 1);
                var run = new XElement(a + "r",
                    rPr,
                    new XElement(a + "t", new XAttribute(xml + "space", "preserve"), lines[i]));
                // Insert before endParaRPr if present; else append to end
                var endPr = p.Element(a + "endParaRPr");
                if (endPr != null) endPr.AddBeforeSelf(run);
                else p.Add(run);
            }
        }

        /// <summary>Word shows the prompt, such as [Text], instead of the text of a node that is still marked as a placeholder.</summary>
        private static void ClearPlaceholderMark(XElement paragraph, string? text) {
            XElement? point = paragraph.Parent?.Parent;
            if (point != null && !string.IsNullOrEmpty(text)) point.Element(point.Name.Namespace + "prSet")?.Attribute("phldr")?.Remove();
        }

        private void InsertRunsWithBreaks(XElement p, XNamespace a, string text, bool bold, bool italic, bool underline, string? rgb, int? fontSize) {
            ClearPlaceholderMark(p, text);
            var lines = (text ?? string.Empty).Split('\n');
            XNamespace xml = XNamespace.Xml;
            for (int i = 0; i < lines.Length; i++) {
                if (i > 0) p.Add(new XElement(a + "br"));
                var rPr = new XElement(a + "rPr");
                if (bold) rPr.SetAttributeValue("b", 1);
                if (italic) rPr.SetAttributeValue("i", 1);
                if (underline) rPr.SetAttributeValue("u", "sng");
                if (fontSize.HasValue) rPr.SetAttributeValue("sz", fontSize.Value);
                var run = new XElement(a + "r",
                    rPr,
                    new XElement(a + "t", new XAttribute(xml + "space", "preserve"), lines[i]));
                if (!string.IsNullOrWhiteSpace(rgb)) {
                    var hex = rgb!.Trim();
                    if (hex.StartsWith("#")) hex = hex.Substring(1);
                    if (hex.Length == 6) {
                        rPr.Add(new XElement(a + "solidFill",
                            new XElement(a + "srgbClr", new XAttribute("val", hex.ToUpper()))));
                    }
                }
                var endPr = p.Element(a + "endParaRPr");
                if (endPr != null) endPr.AddBeforeSelf(run);
                else p.Add(run);
            }
        }

        private WordSmartArtType? TryDetectType() {
            try {
                OfficeXmlNode rel = RelationshipIdsNode();
                string? layoutIdOpt = rel.IsNone ? null : rel.Attribute(R, "lo");
                if (layoutIdOpt is not { Length: > 0 } layoutId) return null;
                string? uid = GetDiagramOwner()?.GetDiagramPart(layoutId, WordDiagramPartKind.Layout)?.Root.Attribute("uniqueId");
                if (uid == null) return null;
                if (uid.EndsWith("/layout/cycle2")) return WordSmartArtType.Cycle;
                // Versions up to 4.1 wrote a process with the identifier of a block list.
                if (uid.EndsWith("/layout/process1") || uid.EndsWith("/layout/default")) return WordSmartArtType.BasicProcess;
                if (uid.EndsWith("/layout/hierarchy1")) return WordSmartArtType.Hierarchy;
                if (uid.EndsWith("/layout/pictureorgchart")) return WordSmartArtType.PictureOrgChart;
                if (uid.EndsWith("/layout/process6") || uid.EndsWith("/layout/continuousblockprocess")) return WordSmartArtType.ContinuousBlockProcess;
                return null;
            } catch { return null; }
        }

        /// <summary>
        /// The <c>dgm:relIds</c> of the diagram's graphic data, or none. Only the schema position is read, so matching
        /// markup in extension lists or alternate content is never taken for the diagram's relationships.
        /// </summary>
        private OfficeXmlNode RelationshipIdsNode() {
            return GraphicDataNode(DrawingNode).Child(Dgm, "relIds");
        }

        internal static OfficeXmlNode GraphicDataNode(OfficeXmlNode drawing) {
            // A frame inside a group or canvas holds its graphic directly.
            OfficeXmlNode frame = drawing.LocalName == "graphicFrame" ? drawing : drawing.Child(Wp, "inline");
            if (frame.IsNone) frame = drawing.Child(Wp, "anchor");
            return frame.Child(A, "graphic").Child(A, "graphicData");
        }

        private void SaveDiagramData(WordPartView dataPart, XDocument xdoc) {
            EnsureDiagramWritable();
            using var output = new MemoryStream();
            xdoc.Save(output);
            dataPart.ReplaceContent(output.ToArray());
            ReplaceReleasedLayout();
        }

        /// <summary>
        /// Gives an edited diagram the current definition of its layout when it still has the one of version 4.1 or before,
        /// which names no algorithm, so that Word draws its items over each other.
        /// </summary>
        private void ReplaceReleasedLayout() {
            WordPartView? part;
            byte[]? current;
            try {
                if (RelationshipIdsNode() is not { Exists: true } ids || ids.Attribute(R, "lo") is not { Length: > 0 } id
                    || (part = GetDiagramOwner()?.GetDiagramPart(id, WordDiagramPartKind.Layout)) is not { Root: { Exists: true } root }
                    || root.Descendants(Dgm, "alg").Any() || TryDetectType() is not { } type || (current = SmartArtBuiltIn.LayoutDefinition(type)) == null) return;
            } catch (Exception exception) when (IsUnreadable(exception)) {
                // The diagram is already changed, and a layout that can't be read isn't one of those versions.
                return;
            }
            part.ReplaceContent(current);
        }

        private void EnsureDiagramWritable() {
            if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("The document is read-only.");
        }

        private static XDocument LoadDiagramXDocument(WordPartView dataPart) => dataPart.ReadDiagramData();

        private WordPartView? GetDiagramOwner() => WordPackageView.PartContaining(_document, DrawingNode);

        private WordPartView GetDiagramDataPart() {
            OfficeXmlNode rel = RelationshipIdsNode();
            string? dataIdOpt = rel.IsNone ? null : rel.Attribute(R, "dm");
            if (dataIdOpt is not { Length: > 0 } dataId) throw new InvalidOperationException("SmartArt data relationship not found.");
            return GetDiagramOwner()?.GetDiagramPart(dataId, WordDiagramPartKind.Data)
                ?? throw new InvalidOperationException("DiagramDataPart not found for SmartArt.");
        }
    }
}
