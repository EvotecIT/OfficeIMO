using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.LegacyDoc.Write {
    internal static partial class LegacyDocWriter {
        /// <summary>The diagnostic code of content a binary DOC save leaves out.</summary>
        internal const string OmittedContentCode = "word-doc-write-omitted";

        [ThreadStatic] private static LegacyDocWriteOmissions? t_omissions;

        /// <summary>
        /// Refuses content the writer can't encode, or, inside a save that leaves such content out, lists it and removes it
        /// from the save's copy of the source with <paramref name="omit"/>. A check that runs after the writer has read
        /// the content passes <paramref name="restart"/> so the encoding starts again without it.
        /// </summary>
        private static void OmitOrRefuse(string message, Action<LegacyDocSourcePackage> omit, bool restart = false) {
            LegacyDocWriteOmissions? omissions = t_omissions;
            LegacyDocSourcePackage? source = t_writingSource;
            if (omissions == null || source == null) throw new NotSupportedException(message);
            omissions.Record(message, location: null);
            omit(source);
            if (restart) throw new LegacyDocWriteRetry();
        }

        /// <summary>Content the writer never reads, such as a VBA project, needs nothing more than its listing.</summary>
        private static void IgnoreAfterListing(LegacyDocSourcePackage source) {
        }

        /// <summary>Removes the drawings whose graphic data has a URI containing <paramref name="uriPart"/>, such as charts.</summary>
        private static void RemoveGraphics(LegacyDocSourcePackage source, string uriPart) {
            foreach (LegacyDocElement root in StoryRoots(source)) {
                foreach (LegacyDocElement data in root.Descendants(OfficeXmlNamespaces.DrawingML, "graphicData").ToList()) {
                    string? uri = data.Attr(OfficeXmlNamespaces.None, "uri");
                    if (uri != null && uri.IndexOf(uriPart, StringComparison.OrdinalIgnoreCase) >= 0) {
                        LegacyDocWriteOmissions.Remove(LegacyDocWriteOmissions.OutermostObject(data));
                    }
                }
            }
        }

        private static void RemoveEmbeddedObjects(LegacyDocSourcePackage source) {
            foreach (LegacyDocElement root in StoryRoots(source)) {
                foreach (LegacyDocElement element in root.Descendants().ToList()) {
                    if (element.Is("object") || element.Is(OfficeXmlNamespaces.VmlOffice, "OLEObject")) {
                        LegacyDocWriteOmissions.Remove(LegacyDocWriteOmissions.OutermostObject(element));
                    }
                }
            }
            RemoveGraphics(source, "/ole");
        }

        /// <summary>Keeps moved text at its destination only, as accepting the move would.</summary>
        private static void AcceptMoves(LegacyDocSourcePackage source) {
            foreach (LegacyDocElement root in StoryRoots(source)) {
                foreach (LegacyDocElement element in root.Descendants().ToList()) {
                    if (!element.Parent.Exists) continue;
                    if (element.Is("moveFromRangeStart") || element.Is("moveFromRangeEnd") || element.Is("moveToRangeStart")
                        || element.Is("moveToRangeEnd") || element.Is("moveFrom")
                        || element.Is("moveTo") && element.Parent.Is("rPr")) {
                        LegacyDocWriteOmissions.Remove(element);
                    } else if (element.Is("moveTo")) {
                        LegacyDocWriteOmissions.Unwrap(element);
                    }
                }
            }
        }

        private static void RemoveCommentsOutsideBody(LegacyDocSourcePackage source, IEnumerable<LegacyDocElement> storyRoots) {
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (LegacyDocElement root in storyRoots) {
                foreach (LegacyDocElement marker in root.Descendants().ToList()) {
                    if ((marker.Is("commentRangeStart") || marker.Is("commentRangeEnd") || marker.Is("commentReference"))
                        && marker.Attr("id") is { } id) {
                        ids.Add(id);
                    }
                }
            }
            foreach (string id in ids) LegacyDocWriteOmissions.RemoveComment(source, id);
        }

        /// <summary>
        /// Encodes the document after the first encoding refused content: on a copy of its source, leaving out each
        /// element the writer refuses and listing it, until the encoding completes.
        /// </summary>
        private sealed class LegacyDocWriteOmissions {
            // A save that keeps refusing after this many omissions is treated as one the format can't hold at all.
            private const int MaximumAttempts = 10_000;

            private readonly Dictionary<string, OfficeDiagnostic> _findings = new(StringComparer.Ordinal);
            private readonly List<OfficeDiagnostic> _ordered = new();
            private readonly HashSet<(OfficeXmlTree Tree, int Node, string Properties)> _stripped = new();
            private readonly Dictionary<(OfficeXmlTree Tree, int Node), int> _chosen = new();

            [ThreadStatic] private static OfficeXmlTree? t_mainDocumentTree;

            internal IReadOnlyList<OfficeDiagnostic> Findings => _ordered;

            internal void Record(string message, string? location) {
                if (_findings.ContainsKey(message)) return;
                var finding = new OfficeDiagnostic(OmittedContentCode, OfficeDiagnosticSeverity.Warning, message, location, "Word",
                    OfficeConversionLossKind.Omission);
                _findings.Add(message, finding);
                _ordered.Add(finding);
            }

            internal byte[] Write(WordDocument document, WordSaveOptions? options, bool isTemplate, out int sectionCount,
                out IReadOnlyCollection<OfficeDiagnostic> approximations) {
                using LegacyDocSourcePackage copy = document.OpenLegacyDocSourceCopy();
                using LegacyDocWriteTrace trace = LegacyDocWriteTrace.Begin();
                LegacyDocWriteOmissions? outer = t_omissions;
                t_omissions = this;
                try {
                    for (int attempt = 0; ; attempt++) {
                        trace.Reset();
                        using var palette = new LegacyDocPaletteProjection();
                        using LegacyDocSourcePackage source = copy.Reread();
                        try {
                            byte[] bytes = WriteDocumentCore(document, options, isTemplate, source, out sectionCount);
                            approximations = palette.Diagnostics;
                            return bytes;
                        } catch (LegacyDocWriteRetry) when (attempt < MaximumAttempts) {
                        } catch (NotSupportedException exception) when (LegacyDocWriteTrace.Capture(exception)) {
                            if (attempt >= MaximumAttempts || exception is LegacyDocUnwritableException
                                || !TryOmit(source, exception, trace.ElementsFor(exception))) {
                                throw;
                            }
                        }
                    }
                } finally {
                    t_omissions = outer;
                }
            }

            /// <summary>Removes the element a refusal is about from the copy, or returns false when no element can carry it.</summary>
            private bool TryOmit(LegacyDocSourcePackage source, NotSupportedException exception, IReadOnlyList<LegacyDocElement> inProgress) {
                // Copies the writer makes for its own reading, such as resolved note formatting, are no place to omit from.
                HashSet<OfficeXmlTree> parts = SourcePartTrees(source);
                LegacyDocElement innermost = inProgress.LastOrDefault(element => parts.Contains(element.Tree) && IsAttached(element));
                if (innermost.IsNone) return false;
                LegacyDocElement element = OutermostObject(innermost);
                // Each rule changes the element (strip, then flatten or remove); meeting it more often than that means
                // the refusal isn't about it.
                _chosen.TryGetValue((element.Tree, element.Node), out int seen);
                if (seen >= 4) return false;
                _chosen[(element.Tree, element.Node)] = seen + 1;
                LegacyDocElement parent = element.Parent;
                if (parent.IsNone) return false;
                string? name = element.WName;
                t_mainDocumentTree = source.Document.Tree;
                if (name is "body" or "hdr" or "ftr" or "footnotes" or "endnotes" or "comments" or "styles" or "numbering"
                    or "settings" or "document") {
                    return false;
                }

                Record(exception.Message, Describe(element));
                if (IsFieldCode(element) || name == "r" && element.Elements().ToList().Any(IsFieldCode)) {
                    KeepFieldResult(element);
                } else if (IsProperty(element, parent)) {
                    RemoveEquivalentProperties(element, parent);
                } else if (name is "hyperlink" or "smartTag" or "customXml" or "fldSimple" or "ins" or "moveTo" or "dir" or "bdo"
                    or "sdtContent") {
                    Unwrap(element);
                } else if (name == "sdt") {
                    UnwrapContentControl(element);
                } else if (name is "r" && StripProperties(element, "rPr")) {
                } else if (name is "p" && StripParagraphProperties(element)) {
                } else if (name is "p" && StripRunProperties(element)) {
                } else if (name is "num" && element.Elements("lvlOverride").Any()) {
                    foreach (LegacyDocElement levelOverride in element.Elements("lvlOverride").ToList()) Remove(levelOverride);
                } else if (name is "style" && StripProperties(element, "pPr")) {
                } else if (name is "style" && StripProperties(element, "rPr")) {
                } else if (name is "tr" && StripProperties(element, "trPr")) {
                } else if (name is "tc" && StripProperties(element, "tcPr")) {
                } else if (name is "tbl" && StripProperties(element, "tblPr")) {
                } else if (name is "tbl" or "tr" or "tc") {
                    Flatten(name == "tbl" ? element : Ancestor(element, "tbl"));
                } else if (name is "bookmarkStart" or "bookmarkEnd") {
                    RemoveMarkers(element, "bookmarkStart", "bookmarkEnd");
                } else if (name is "commentRangeStart" or "commentRangeEnd" or "commentReference" or "comment") {
                    RemoveComment(source, element.Attr("id"));
                } else if (name is "footnoteReference" or "footnote") {
                    RemoveNote(source, element.Attr("id"), "footnote", "footnoteReference", source.Footnotes);
                } else if (name is "endnoteReference" or "endnote") {
                    RemoveNote(source, element.Attr("id"), "endnote", "endnoteReference", source.Endnotes);
                } else {
                    Remove(element);
                }
                return true;
            }

            private static HashSet<OfficeXmlTree> SourcePartTrees(LegacyDocSourcePackage source) {
                var trees = new HashSet<OfficeXmlTree>();
                foreach (LegacyDocElement root in StoryRoots(source).Concat(new[] {
                             source.Root(source.MainPart(WordPackageView.StylesRelationshipType)), source.Numbering, source.Settings })) {
                    if (root.Exists) trees.Add(root.Tree);
                }
                return trees;
            }

            private static bool IsAttached(LegacyDocElement element) {
                LegacyDocElement top = element;
                while (top.Parent.Exists) top = top.Parent;
                return top.Node == top.Tree.Root;
            }

            // Pictures, objects and equations are left out whole: part of one is not a faithful rendering of it.
            internal static LegacyDocElement OutermostObject(LegacyDocElement element) {
                LegacyDocElement found = element;
                for (LegacyDocElement current = element; current.Exists; current = current.Parent) {
                    if (current.Is("drawing") || current.Is("pict") || current.Is("object")
                        || current.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")
                        || current.Is(OfficeXmlNamespaces.Math, "oMathPara")
                        || current.Is(OfficeXmlNamespaces.Math, "oMath")) {
                        found = current;
                    }
                }
                return found;
            }

            private static bool IsProperty(LegacyDocElement element, LegacyDocElement parent) {
                if (parent.Namespace != LegacyDocElement.W) return false;
                string name = parent.LocalName;
                return name.EndsWith("Pr", StringComparison.Ordinal) || name.EndsWith("PrEx", StringComparison.Ordinal)
                    || name.EndsWith("Bdr", StringComparison.Ordinal) || name.EndsWith("Borders", StringComparison.Ordinal)
                    || name.EndsWith("Mar", StringComparison.Ordinal)
                    || name is "tabs" or "cols" or "settings" or "lvl" or "style" or "abstractNum" or "num" or "lvlOverride"
                        or "docDefaults" or "rPrDefault" or "pPrDefault" or "tblStylePr" or "latentStyles" or "compat"
                    || element.Is("tab") && parent.Is("tabs");
            }

            // Formatting that one save refuses is refused wherever it repeats, so it is left out everywhere in one step.
            private static void RemoveEquivalentProperties(LegacyDocElement element, LegacyDocElement parent) {
                if (element.HasElements) {
                    Remove(element);
                    return;
                }
                OfficeXmlTree tree = element.Tree;
                string signature = Signature(element);
                int namespaceId = element.Namespace;
                string localName = element.LocalName;
                string parentName = parent.LocalName;
                var root = new LegacyDocElement(tree, tree.Root);
                foreach (LegacyDocElement candidate in root.Descendants(namespaceId, localName).ToList()) {
                    if (candidate.HasElements || !string.Equals(candidate.Parent.LocalName, parentName, StringComparison.Ordinal)) continue;
                    if (string.Equals(Signature(candidate), signature, StringComparison.Ordinal)) Remove(candidate);
                }
                if (element.Parent.Exists) Remove(element);
            }

            private static string Signature(LegacyDocElement element) {
                OfficeXmlTree tree = element.Tree;
                int count = tree.AttributeCountOf(element.Node);
                var parts = new List<string>(count);
                for (int index = 0; index < count; index++) {
                    OfficeXmlName name = tree.AttributeNameAt(element.Node, index);
                    parts.Add(name.NamespaceId + ":" + name.LocalName + "=" + tree.AttributeValueAt(element.Node, index));
                }
                parts.Sort(StringComparer.Ordinal);
                return string.Join("\u0001", parts);
            }

            private bool StripProperties(LegacyDocElement element, string propertyName) {
                LegacyDocElement properties = element.Child(propertyName);
                if (properties.IsNone || !_stripped.Add((element.Tree, element.Node, propertyName))) return false;
                Remove(properties);
                return true;
            }

            // A paragraph keeps its section break; the rest of its formatting goes first, and the paragraph only after that.
            private bool StripParagraphProperties(LegacyDocElement paragraph) {
                LegacyDocElement properties = paragraph.Child("pPr");
                if (properties.IsNone || !_stripped.Add((paragraph.Tree, paragraph.Node, "pPr"))) return false;
                bool removed = false;
                bool mainStory = paragraph.Tree == t_mainDocumentTree;
                foreach (LegacyDocElement property in properties.Elements().ToList()) {
                    if (property.Is("sectPr") && mainStory) continue;
                    Remove(property);
                    removed = true;
                }
                return removed;
            }

            // Runs keep their text when their formatting is what the paragraph can't carry.
            private bool StripRunProperties(LegacyDocElement paragraph) {
                if (!_stripped.Add((paragraph.Tree, paragraph.Node, "runs"))) return false;
                bool removed = false;
                foreach (LegacyDocElement properties in paragraph.Descendants("rPr").ToList()) {
                    if (properties.Parent.Is("pPr")) continue;
                    Remove(properties);
                    removed = true;
                }
                return removed;
            }

            private static bool IsFieldCode(LegacyDocElement element) =>
                element.Is("fldChar") || element.Is("instrText") || element.Is("delInstrText");

            /// <summary>
            /// A complex field the format can't hold becomes its result text: the field characters and instructions of the
            /// field around <paramref name="element"/> go, the runs between its separator and end stay.
            /// </summary>
            private static void KeepFieldResult(LegacyDocElement element) {
                LegacyDocElement paragraph = element.Is("p") ? element : Ancestor(element, "p");
                if (paragraph.IsNone) {
                    Remove(element);
                    return;
                }
                List<LegacyDocElement> codes = paragraph.Descendants().ToList().Where(IsFieldCode).ToList();
                LegacyDocElement anchor = IsFieldCode(element) ? element : element.Descendants().ToList().FirstOrDefault(IsFieldCode);
                int position = codes.IndexOf(anchor);
                int first = 0, last = codes.Count - 1;
                if (position >= 0) {
                    first = position;
                    for (int depth = 0, index = position; index >= 0; index--) {
                        string? type = codes[index].Is("fldChar") ? codes[index].Attr("fldCharType") : null;
                        if (type == "end" && index != position) depth++;
                        if (type == "begin" && depth-- == 0) {
                            first = index;
                            break;
                        }
                    }
                    for (int depth = 0, index = first + 1; index < codes.Count; index++) {
                        string? type = codes[index].Is("fldChar") ? codes[index].Attr("fldCharType") : null;
                        if (type == "begin") depth++;
                        if (type == "end" && depth-- == 0) {
                            last = index;
                            break;
                        }
                    }
                }
                for (int index = first; index <= last; index++) RemoveMarkerOrRun(codes[index]);
            }

            // A table the format can't hold keeps its text: the paragraphs of its cells take its place.
            private static void Flatten(LegacyDocElement table) {
                if (table.IsNone || table.Parent.IsNone) return;
                OfficeXmlTree tree = table.Tree;
                foreach (LegacyDocElement block in table.Descendants().ToList()) {
                    if (!(block.Is("p") || block.Is("tbl")) || !block.Parent.Is("tc")) continue;
                    if (Ancestor(block.Parent, "tbl") != table) continue;
                    tree.Remove(block.Node);
                    tree.InsertBefore(table.Parent.Node, block.Node, table.Node);
                }
                Remove(table);
            }

            private static LegacyDocElement Ancestor(LegacyDocElement element, string localName) {
                for (LegacyDocElement current = element.Parent; current.Exists; current = current.Parent) {
                    if (current.Is(localName)) return current;
                }
                return LegacyDocElement.None;
            }

            internal static void Unwrap(LegacyDocElement element) => element.Tree.UnwrapElement(element.Node);

            private static void UnwrapContentControl(LegacyDocElement contentControl) {
                foreach (LegacyDocElement child in contentControl.Elements().ToList()) {
                    if (child.Is("sdtContent")) Unwrap(child);
                    else Remove(child);
                }
                Unwrap(contentControl);
            }

            private static void RemoveMarkers(LegacyDocElement element, string startName, string endName) {
                string? id = element.Attr("id");
                OfficeXmlTree tree = element.Tree;
                var root = new LegacyDocElement(tree, tree.Root);
                if (id != null) {
                    foreach (LegacyDocElement marker in root.Descendants().ToList()) {
                        if ((marker.Is(startName) || marker.Is(endName)) && string.Equals(marker.Attr("id"), id, StringComparison.Ordinal)) {
                            Remove(marker);
                        }
                    }
                }
                if (element.Parent.Exists) Remove(element);
            }

            // A comment goes with its markers in every story, so no story points at a comment the save left out.
            internal static void RemoveComment(LegacyDocSourcePackage source, string? id) {
                foreach (LegacyDocElement root in StoryRoots(source)) {
                    foreach (LegacyDocElement marker in root.Descendants().ToList()) {
                        if ((marker.Is("commentRangeStart") || marker.Is("commentRangeEnd") || marker.Is("commentReference"))
                            && string.Equals(marker.Attr("id"), id, StringComparison.Ordinal)) {
                            RemoveMarkerOrRun(marker);
                        }
                    }
                }
                foreach (LegacyDocElement comment in source.Comments.Elements("comment").ToList()) {
                    if (string.Equals(comment.Attr("id"), id, StringComparison.Ordinal)) Remove(comment);
                }
            }

            internal static void RemoveNote(LegacyDocSourcePackage source, string? id, string noteName, string referenceName, LegacyDocElement notes) {
                foreach (LegacyDocElement root in StoryRoots(source)) {
                    foreach (LegacyDocElement reference in root.Descendants(referenceName).ToList()) {
                        if (string.Equals(reference.Attr("id"), id, StringComparison.Ordinal)) RemoveMarkerOrRun(reference);
                    }
                }
                foreach (LegacyDocElement note in notes.Elements(noteName).ToList()) {
                    if (string.Equals(note.Attr("id"), id, StringComparison.Ordinal)) Remove(note);
                }
            }

            // A reference that is all its run holds leaves with the run, so no empty formatted run stays behind.
            internal static void RemoveMarkerOrRun(LegacyDocElement marker) {
                LegacyDocElement run = marker.Parent;
                if (run.Is("r") && run.Elements().ToList().All(child => child == marker || child.Is("rPr"))) {
                    Remove(run);
                } else if (marker.Parent.Exists) {
                    Remove(marker);
                }
            }

            internal static void Remove(LegacyDocElement element) {
                if (element.Exists && element.Parent.Exists) element.Tree.Remove(element.Node);
            }

            private static string Describe(LegacyDocElement element) {
                LegacyDocElement parent = element.Parent;
                return parent.Exists ? parent.LocalName + "/" + element.LocalName : element.LocalName;
            }
        }

        /// <summary>The roots of every story of the source: the body, headers, footers, notes and comments.</summary>
        /// <summary>The style definition with this id in the styles part being written, or none.</summary>
        private static LegacyDocElement AuthoredStyle(string styleId) {
            if (t_omissions == null || t_writingSource is not LegacyDocSourcePackage source) return LegacyDocElement.None;
            foreach (LegacyDocElement style in source.Styles.Definitions) {
                if (LegacyDocStyleCatalog.StyleId(style) == styleId) return style;
            }
            return LegacyDocElement.None;
        }

        private static IEnumerable<LegacyDocElement> StoryRoots(LegacyDocSourcePackage source) {
            yield return source.Document;
            foreach (LegacyDocRelatedPart header in source.HeaderParts) yield return source.Root(header.PartName);
            foreach (LegacyDocRelatedPart footer in source.FooterParts) yield return source.Root(footer.PartName);
            yield return source.Footnotes;
            yield return source.Endnotes;
            yield return source.Comments;
        }

        /// <summary>Starts the encoding again after content was left out of the source copy.</summary>
        private sealed class LegacyDocWriteRetry : Exception {
        }
    }

    /// <summary>
    /// A refusal no omission can resolve: a limit of the binary DOC format itself, such as the number of bookmarks or the
    /// size of a formatting page, or a source the writer can't take at all. The save refuses whatever the loss policy.
    /// </summary>
    internal sealed class LegacyDocUnwritableException : NotSupportedException {
        internal LegacyDocUnwritableException(string message) : base(message) {
        }
    }
}
