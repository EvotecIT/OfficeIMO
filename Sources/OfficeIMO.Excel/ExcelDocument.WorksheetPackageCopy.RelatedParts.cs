using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Security.Cryptography;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int VmlShapeIdBlockSize = 1024;


        private static Regex VmlIdMapDataPattern => VmlCopyPatterns.IdMapData;

        private static Regex VmlShapeIdPattern => VmlCopyPatterns.ShapeId;

        private static Encoding VmlByteTransparentEncoding => VmlCopyPatterns.ByteTransparentEncoding;

        // Only worksheet copies use these; a holder keeps them out of the workbook type's initializer.
        private static class VmlCopyPatterns {
            internal static readonly Regex IdMapData = new Regex(
                @"(<(?:[A-Za-z_][\w.-]*:)?idmap\b[^>]*?\bdata\s*=\s*[""'])([^""']*)([""'])",
                RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

            internal static readonly Regex ShapeId = new Regex(
                @"_x0000_s(\d+)",
                RegexOptions.CultureInvariant);

            // ISO-8859-1 maps every byte to one character, so VML (which is often not
            // well-formed XML) round-trips byte for byte while ASCII ids are rewritten.
            internal static readonly Encoding ByteTransparentEncoding = Encoding.GetEncoding(28591);
        }

        /// <summary>
        /// Clones the parts behind drawings, legacy and threaded comments, header/footer VML,
        /// background pictures and external hyperlinks into the copied worksheet part and
        /// points the copied worksheet XML at the new relationship ids.
        /// References whose source relationship cannot be resolved are removed.
        /// </summary>
        private void CopyRelationshipBackedWorksheetFeatures(ExcelDocument sourceDocument, ExcelSheet sourceSheet, ExcelPartRef copiedPart) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef sourcePart = ExcelPartRef.Worksheet(sourceSheet);
            OfficeXmlNode worksheet = copiedPart.Root;
            if (worksheet.IsNone) throw new InvalidOperationException("Worksheet is missing.");
            sourceSheet.CommitCommentVmlChanges();
            _extensionIdsUnchecked = true;
            var cloner = new RelatedPartCloner();

            CloneWorksheetRelatedParts(worksheet, "drawing", ExcelPartKind.Drawings);
            CloneWorksheetRelatedParts(worksheet, "legacyDrawing", ExcelPartKind.VmlDrawing);
            CloneWorksheetRelatedParts(worksheet, "legacyDrawingHF", ExcelPartKind.VmlDrawing);
            CloneWorksheetRelatedParts(worksheet, "picture", ExcelPartKind.Image);

            ExcelPartRef sourceCommentsPart = sourcePart.FirstPartOfKind(ExcelPartKind.WorksheetComments);
            if (sourceCommentsPart.Exists) {
                cloner.Clone(sourceCommentsPart, copiedPart, MakeUnusedRelationshipId(copiedPart));
            }

            foreach (ExcelPartRef sourceThreadedCommentsPart in sourcePart.PartsOfKind(ExcelPartKind.ThreadedComments).ToList()) {
                cloner.Clone(sourceThreadedCommentsPart, copiedPart, MakeUnusedRelationshipId(copiedPart));
            }

            CopyWorksheetHyperlinkRelationships(sourcePart, copiedPart, worksheet);
            RemoveCopiedSlicerAndTimelineFrames(copiedPart);
            IReadOnlyDictionary<ExcelPartRef, Dictionary<int, int>> shapeBlockMaps = RenumberCopiedVmlShapeIds(copiedPart);
            RemapCopiedDrawingVmlShapeReferences(copiedPart, worksheet, shapeBlockMaps);
            CopyFormControls(sourcePart, copiedPart, worksheet, shapeBlockMaps);
            RemapCopiedThreadedComments(sourceDocument, copiedPart);

            void CloneWorksheetRelatedParts(OfficeXmlNode root, string localName, ExcelPartKind kind) {
                foreach (OfficeXmlNode reference in root.Children(ns, localName).ToList()) {
                    string? id = CloneWorksheetRelatedPart(sourcePart, copiedPart, kind, reference.Attribute(OfficeXmlNamespaces.Relationships, "id"), cloner);
                    if (id == null) {
                        reference.Remove();
                    } else {
                        reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                    }
                }
            }
        }

        /// <summary>
        /// Removes drawing anchors for slicers and timelines, together with any
        /// <c>mc:AlternateContent</c> wrapper, because the copy does not carry the
        /// slicer and timeline parts those frames point to.
        /// </summary>
        private static void RemoveCopiedSlicerAndTimelineFrames(ExcelPartRef copiedPart) {
            ExcelPartRef drawingsPart = copiedPart.Drawings;
            OfficeXmlNode drawing = drawingsPart.Root;
            if (drawing.IsNone) {
                return;
            }

            bool changed = false;
            foreach (OfficeXmlNode anchor in drawing.Children().ToList()) {
                // Match by name: frames inside mc:AlternateContent may be unknown elements rather than typed GraphicData.
                bool isSlicerOrTimeline = Descendants(anchor)
                    .Where(_ => string.Equals(_.LocalName, "graphicData", StringComparison.Ordinal))
                    .Select(_ => _.Attributes().FirstOrDefault(_ => string.Equals(_.LocalName, "uri", StringComparison.Ordinal)).Value)
                    .Any(_ => string.Equals(_, SlicerGraphicDataUri, StringComparison.OrdinalIgnoreCase)
                        || string.Equals(_, TimelineGraphicDataUri, StringComparison.OrdinalIgnoreCase));
                if (isSlicerOrTimeline) {
                    anchor.Remove();
                    changed = true;
                }
            }

            if (changed) {
                drawingsPart.SaveRoot();
            }
        }

        /// <summary>
        /// Keeps drawing shapes that point at legacy VML shapes (<c>a14:compatExt spid</c>)
        /// in step with the renumbered VML shape ids. Such a shape has the number as its own id too, without which Excel
        /// shows it as another shape beside the control, and connectors refer to that id.
        /// </summary>
        private static void RemapCopiedDrawingVmlShapeReferences(
            ExcelPartRef copiedPart,
            OfficeXmlNode worksheet,
            IReadOnlyDictionary<ExcelPartRef, Dictionary<int, int>> shapeBlockMaps) {
            ExcelPartRef drawingsPart = copiedPart.Drawings;
            OfficeXmlNode drawing = drawingsPart.Root;
            string? legacyDrawingId = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "legacyDrawing").Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (drawing.IsNone
                || string.IsNullOrWhiteSpace(legacyDrawingId)
                || TryGetRelatedPart(copiedPart, legacyDrawingId!) is not { Kind: ExcelPartKind.VmlDrawing } vmlPart
                || !shapeBlockMaps.TryGetValue(vmlPart, out Dictionary<int, int>? blockMap)
                || blockMap.Count == 0) {
                return;
            }

            bool changed = false;
            const int xdr = OfficeXmlNamespaces.SpreadsheetDrawing;
            var renumbered = new Dictionary<uint, uint>();
            foreach (OfficeXmlNode element in Descendants(drawing)) {
                foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                    if (!string.Equals(attribute.LocalName, "spid", StringComparison.Ordinal) || attribute.Value == null) {
                        continue;
                    }

                    Match match = VmlShapeIdPattern.Match(attribute.Value);
                    if (!match.Success
                        || match.Index != 0
                        || match.Length != attribute.Value.Length
                        || !int.TryParse(match.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int shapeId)
                        || !blockMap.TryGetValue(shapeId / VmlShapeIdBlockSize, out int targetBlock)) {
                        continue;
                    }

                    int targetShapeId = (targetBlock * VmlShapeIdBlockSize) + (shapeId % VmlShapeIdBlockSize);
                    ExcelPartRef.SetQualifiedAttribute(element, attribute.NamespaceUri, attribute.LocalName,
                        "_x0000_s" + targetShapeId.ToString(CultureInfo.InvariantCulture));
                    changed = true;
                    OfficeXmlNode names = element.Parent;
                    while (names.Exists && !names.Is(xdr, "cNvPr")) names = names.Parent;
                    if (names.Exists) {
                        if (names.UInt32Attribute("id") is uint id) renumbered[id] = (uint)targetShapeId;
                        names.SetUInt32Attribute("id", (uint)targetShapeId);
                    }
                }
            }
            foreach (OfficeXmlNode connection in Descendants(drawing).Where(static node => node.LocalName is "stCxn" or "endCxn").ToList()) {
                if (connection.UInt32Attribute("id") is uint id && renumbered.TryGetValue(id, out uint target)) connection.SetUInt32Attribute("id", target);
            }

            if (changed) {
                drawingsPart.SaveRoot();
            }
        }

        /// <summary>
        /// Gives the copied form controls their own state parts and the numbers of their copied shapes. Controls with other parts,
        /// such as ActiveX controls, are not copied. Excel wraps the controls of a worksheet in <c>mc:AlternateContent</c>.
        /// </summary>
        private static void CopyFormControls(ExcelPartRef sourcePart, ExcelPartRef copiedPart, OfficeXmlNode worksheet,
            IReadOnlyDictionary<ExcelPartRef, Dictionary<int, int>> shapeBlockMaps) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            string? drawingId = worksheet.Child(ns, "legacyDrawing").Attribute(OfficeXmlNamespaces.Relationships, "id");
            Dictionary<int, int>? blocks = null;
            if (!string.IsNullOrWhiteSpace(drawingId) && TryGetRelatedPart(copiedPart, drawingId!) is { } vmlPart) shapeBlockMaps.TryGetValue(vmlPart, out blocks);
            foreach (OfficeXmlNode child in worksheet.Children().ToList()) {
                List<OfficeXmlNode> controls = child.Descendants(ns, "control").ToList();
                int kept = 0;
                foreach (OfficeXmlNode control in controls) {
                    string? sourceId = control.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (string.IsNullOrWhiteSpace(sourceId) || TryGetRelatedPart(sourcePart, sourceId!) is not { Kind: ExcelPartKind.ControlProperties } source) {
                        control.Remove();
                        continue;
                    }
                    kept++;
                    string id = MakeUnusedRelationshipId(copiedPart);
                    ExcelPartRef state = copiedPart.AddNewPart(ExcelPartKind.ControlProperties, id);
                    if (!source.TrySaveLoadedRootTo(state)) {
                        using Stream content = source.OpenRead();
                        state.Feed(content);
                    }
                    control.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                    if (control.UInt32Attribute("shapeId") is uint number && blocks != null && blocks.TryGetValue((int)(number / VmlShapeIdBlockSize), out int block)) {
                        control.SetUInt32Attribute("shapeId", (uint)block * VmlShapeIdBlockSize + number % VmlShapeIdBlockSize);
                    }
                }
                if (controls.Count != 0 && kept == 0) child.Remove();
            }
        }

        private static string? CloneWorksheetRelatedPart(
            ExcelPartRef sourcePart,
            ExcelPartRef copiedPart,
            ExcelPartKind kind,
            string? sourceRelationshipId,
            RelatedPartCloner cloner) {
            if (string.IsNullOrWhiteSpace(sourceRelationshipId)
                || TryGetRelatedPart(sourcePart, sourceRelationshipId!) is not { } related
                || related.Kind != kind) {
                return null;
            }

            string relationshipId = MakeUnusedRelationshipId(copiedPart);
            cloner.Clone(related, copiedPart, relationshipId);
            return relationshipId;
        }

        private static ExcelPartRef? TryGetRelatedPart(ExcelPartRef container, string relationshipId) {
            foreach ((string id, ExcelPartRef part) in container.Parts) {
                if (string.Equals(id, relationshipId, StringComparison.Ordinal)) {
                    return part;
                }
            }

            return null;
        }

        private static void CopyWorksheetHyperlinkRelationships(ExcelPartRef sourcePart, ExcelPartRef copiedPart, OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            var copiedRelationshipIds = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode hyperlinks in worksheet.Children(ns, "hyperlinks").ToList()) {
                foreach (OfficeXmlNode hyperlink in hyperlinks.Children(ns, "hyperlink").ToList()
                    .Where(_ => _.Attribute(OfficeXmlNamespaces.Relationships, "id") != null).ToList()) {
                    string sourceRelationshipId = hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id") ?? string.Empty;
                    if (!copiedRelationshipIds.TryGetValue(sourceRelationshipId, out string? relationshipId)) {
                        (string Id, Uri Target, bool IsExternal)? sourceRelationship = null;
                        foreach (var candidate in sourcePart.Hyperlinks()) {
                            if (string.Equals(candidate.Id, sourceRelationshipId, StringComparison.Ordinal)) {
                                sourceRelationship = candidate;
                                break;
                            }
                        }

                        if (sourceRelationship == null) {
                            hyperlink.Remove();
                            continue;
                        }

                        relationshipId = MakeUnusedRelationshipId(copiedPart);
                        copiedPart.AddHyperlink(sourceRelationship.Value.Target, sourceRelationship.Value.IsExternal, relationshipId);
                        copiedRelationshipIds.Add(sourceRelationshipId, relationshipId);
                    }

                    hyperlink.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
                }

                if (hyperlinks.Child(ns, "hyperlink").IsNone) {
                    hyperlinks.Remove();
                }
            }
        }

        /// <summary>
        /// Moves each copied VML drawing onto shape-id blocks no other VML drawing in this
        /// workbook uses, so comment and header/footer shapes keep workbook-unique ids.
        /// </summary>
        private IReadOnlyDictionary<ExcelPartRef, Dictionary<int, int>> RenumberCopiedVmlShapeIds(ExcelPartRef copiedPart) {
            var blockMaps = new Dictionary<ExcelPartRef, Dictionary<int, int>>();
            foreach (ExcelPartRef vmlPart in copiedPart.PartsOfKind(ExcelPartKind.VmlDrawing).ToList()) {
                string text = ReadVmlText(vmlPart);
                HashSet<int> usedBlocks = CollectUsedVmlShapeBlocks(vmlPart);
                int nextBlock = usedBlocks.Count == 0 ? 1 : usedBlocks.Max() + 1;
                var blockMap = new Dictionary<int, int>();
                blockMaps[vmlPart] = blockMap;
                int MapBlock(int sourceBlock) {
                    if (!blockMap.TryGetValue(sourceBlock, out int targetBlock)) {
                        targetBlock = nextBlock++;
                        blockMap.Add(sourceBlock, targetBlock);
                    }

                    return targetBlock;
                }

                string MapBlockList(string blockList) {
                    var mapped = new List<string>();
                    foreach (string item in blockList.Split(',')) {
                        string trimmed = item.Trim();
                        if (trimmed.Length == 0) {
                            continue;
                        }

                        if (int.TryParse(trimmed, NumberStyles.None, CultureInfo.InvariantCulture, out int block)) {
                            mapped.Add(MapBlock(block).ToString(CultureInfo.InvariantCulture));
                        } else {
                            mapped.Add(trimmed);
                        }
                    }

                    return string.Join(",", mapped);
                }

                string renumbered = VmlIdMapDataPattern.Replace(text, _ => _.Groups[1].Value + MapBlockList(_.Groups[2].Value) + _.Groups[3].Value);
                renumbered = VmlShapeIdPattern.Replace(renumbered, _ => {
                    if (!int.TryParse(_.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int shapeId)) {
                        return _.Value;
                    }

                    int targetShapeId = (MapBlock(shapeId / VmlShapeIdBlockSize) * VmlShapeIdBlockSize) + (shapeId % VmlShapeIdBlockSize);
                    return "_x0000_s" + targetShapeId.ToString(CultureInfo.InvariantCulture);
                });

                if (string.Equals(renumbered, text, StringComparison.Ordinal)) {
                    continue;
                }

                using Stream stream = vmlPart.OpenWrite();
                byte[] bytes = VmlByteTransparentEncoding.GetBytes(renumbered);
                stream.Write(bytes, 0, bytes.Length);
            }

            return blockMaps;
        }

        private HashSet<int> CollectUsedVmlShapeBlocks(ExcelPartRef excludedPart) {
            ExcelSheet.CommitPendingCommentDrawings(ExcelPartRef.Workbook(this));
            var blocks = new HashSet<int>();
            var visited = new HashSet<ExcelPartRef>();
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(this)) {
                foreach (ExcelPartRef vmlPart in worksheetPart.PartsOfKind(ExcelPartKind.VmlDrawing)) {
                    if (vmlPart == excludedPart || !visited.Add(vmlPart)) {
                        continue;
                    }

                    string text = ReadVmlText(vmlPart);
                    foreach (Match match in VmlIdMapDataPattern.Matches(text)) {
                        foreach (string item in match.Groups[2].Value.Split(',')) {
                            if (int.TryParse(item.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int block)) {
                                blocks.Add(block);
                            }
                        }
                    }

                    foreach (Match match in VmlShapeIdPattern.Matches(text)) {
                        if (int.TryParse(match.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int shapeId)) {
                            blocks.Add(shapeId / VmlShapeIdBlockSize);
                        }
                    }
                }
            }

            return blocks;
        }

        private static string ReadVmlText(ExcelPartRef vmlPart) {
            using Stream stream = vmlPart.OpenRead();
            using var reader = new StreamReader(stream, VmlByteTransparentEncoding, detectEncodingFromByteOrderMarks: false);
            return reader.ReadToEnd();
        }

        /// <summary>
        /// Gives copied threaded comments new workbook-unique ids, keeps legacy comment
        /// placeholders linked to them and brings the people they reference into this workbook.
        /// </summary>
        private void RemapCopiedThreadedComments(ExcelDocument sourceDocument, ExcelPartRef copiedPart) {
            var commentParts = copiedPart.PartsOfKind(ExcelPartKind.ThreadedComments)
                .Where(_ => _.Root.Exists)
                .ToList();
            if (commentParts.Count == 0) {
                return;
            }

            var idMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelPartRef part in commentParts) {
                foreach (OfficeXmlNode comment in ThreadedChildren(part.Root, "threadedComment")) {
                    string? id = comment.Attribute("id");
                    if (!string.IsNullOrWhiteSpace(id) && !idMap.ContainsKey(id!)) {
                        idMap.Add(id!, "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}");
                    }
                }
            }

            var personIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelPartRef part in commentParts) {
                foreach (OfficeXmlNode comment in ThreadedChildren(part.Root, "threadedComment")) {
                    string? commentPersonId = comment.Attribute("personId");
                    if (!string.IsNullOrWhiteSpace(commentPersonId)) personIds.Add(commentPersonId!);
                    foreach (OfficeXmlNode mention in ThreadedMentions(comment)) {
                        string? mentionPersonId = mention.Attribute("mentionpersonId");
                        if (!string.IsNullOrWhiteSpace(mentionPersonId)) personIds.Add(mentionPersonId!);
                    }
                }
            }
            ExcelPartRef sourceWorkbookPart = ExcelPartRef.Workbook(sourceDocument);
            IReadOnlyDictionary<string, string> personIdMap = sourceWorkbookPart == ExcelPartRef.Workbook(this)
                ? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                : CopyReferencedWorkbookPersons(sourceWorkbookPart, personIds);
            foreach (ExcelPartRef part in commentParts) {
                foreach (OfficeXmlNode comment in ThreadedChildren(part.Root, "threadedComment")) {
                    if (comment.Attribute("id") is string id && idMap.TryGetValue(id, out string? newId)) {
                        comment.SetAttribute("id", newId);
                    }

                    if (comment.Attribute("parentId") is string parentId && idMap.TryGetValue(parentId, out string? newParentId)) {
                        comment.SetAttribute("parentId", newParentId);
                    }

                    if (comment.Attribute("personId") is string personId && personIdMap.TryGetValue(personId, out string? newPersonId)) {
                        comment.SetAttribute("personId", newPersonId);
                    }
                    foreach (OfficeXmlNode mention in ThreadedMentions(comment)) {
                        if (mention.Attribute("mentionpersonId") is string mentionedId && personIdMap.TryGetValue(mentionedId, out string? newMentionedId)) {
                            mention.SetAttribute("mentionpersonId", newMentionedId);
                        }
                    }
                }

                part.SaveRoot();
            }

            RemapLegacyThreadedCommentPlaceholders(copiedPart.FirstPartOfKind(ExcelPartKind.WorksheetComments), idMap);
        }

        /// <summary>The threaded-comments children of <paramref name="parent"/> with this name.</summary>
        private static List<OfficeXmlNode> ThreadedChildren(OfficeXmlNode parent, string localName) =>
            parent.Children().ToList().Where(child => child.Is(ThreadedCommentsNamespace, localName)).ToList();

        /// <summary>The mentions below a threaded comment.</summary>
        private static List<OfficeXmlNode> ThreadedMentions(OfficeXmlNode comment) =>
            Descendants(comment).Where(element => element.Is(ThreadedCommentsNamespace, "mention")).ToList();

        private static void RemapLegacyThreadedCommentPlaceholders(ExcelPartRef commentsPart, IReadOnlyDictionary<string, string> idMap) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode comments = commentsPart.Root;
            if (comments.IsNone) {
                return;
            }

            const string threadedAuthorPrefix = "tc=";
            bool changed = false;
            foreach (OfficeXmlNode author in comments.Child(ns, "authors").Children(ns, "author").ToList()) {
                string text = author.InnerText;
                if (text.StartsWith(threadedAuthorPrefix, StringComparison.OrdinalIgnoreCase)
                    && idMap.TryGetValue(text.Substring(threadedAuthorPrefix.Length), out string? newId)) {
                    author.SetInnerText(threadedAuthorPrefix + newId);
                    changed = true;
                }
            }

            foreach (OfficeXmlNode comment in comments.Child(ns, "commentList").Children(ns, "comment").ToList()) {
                foreach (OfficeXmlAttribute attribute in comment.Attributes()) {
                    if (string.Equals(attribute.LocalName, "uid", StringComparison.Ordinal)
                        && attribute.Value != null
                        && idMap.TryGetValue(attribute.Value, out string? newId)) {
                        ExcelPartRef.SetQualifiedAttribute(comment, attribute.NamespaceUri, attribute.LocalName, newId);
                        changed = true;
                    }
                }
            }

            if (changed) {
                commentsPart.SaveRoot();
            }
        }

        /// <summary>The people of a workbook's person parts, in part order.</summary>
        private static IEnumerable<OfficeXmlNode> ReadWorkbookPersons(ExcelPartRef workbookPart) =>
            workbookPart.PartsOfKind(ExcelPartKind.WorkbookPeople)
                .SelectMany(part => part.Root.IsNone ? new List<OfficeXmlNode>() : ThreadedChildren(part.Root, "person"));

        private IReadOnlyDictionary<string, string> CopyReferencedWorkbookPersons(ExcelPartRef sourceWorkbookPart, IReadOnlyCollection<string> personIds) {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (personIds.Count == 0) return result;

            ExcelPartRef workbookPart = ExcelPartRef.Workbook(this);
            var existing = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode person in ReadWorkbookPersons(workbookPart)) {
                string? id = person.Attribute("id");
                if (!string.IsNullOrWhiteSpace(id) && !existing.ContainsKey(id!)) existing.Add(id!, person);
            }
            var sourcePersons = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode person in ReadWorkbookPersons(sourceWorkbookPart)) {
                string? id = person.Attribute("id");
                if (!string.IsNullOrWhiteSpace(id) && !sourcePersons.ContainsKey(id!)) sourcePersons.Add(id!, person);
            }

            ExcelPartRef personPart = default;
            OfficeXmlNode targetList = default;
            foreach (string personId in personIds) {
                sourcePersons.TryGetValue(personId, out OfficeXmlNode sourcePerson);
                string targetId = personId;
                if (existing.TryGetValue(personId, out OfficeXmlNode targetPerson)) {
                    if (sourcePerson.Exists && SamePerson(targetPerson, sourcePerson)) continue;
                    // Derive the replacement from the original identity so later imports of the
                    // same source person reuse it without conflating two people with the same name.
                    int salt = 0;
                    do {
                        targetId = CreateCopiedPersonId(personId, sourcePerson.Exists ? ExcelPartRef.ReadMarkupText(sourcePerson) : null, salt++);
                    } while (sourcePersons.ContainsKey(targetId)
                        || (existing.TryGetValue(targetId, out targetPerson)
                            && (sourcePerson.IsNone || !SamePerson(targetPerson, sourcePerson))));
                    result.Add(personId, targetId);
                    if (existing.ContainsKey(targetId)) continue;
                }
                // An unresolved source reference stays unresolved, even if its original ID
                // collided with a target person. Never invent an author for it.
                if (sourcePerson.IsNone) continue;
                if (targetList.IsNone) {
                    personPart = workbookPart.FirstPartOfKind(ExcelPartKind.WorkbookPeople);
                    if (personPart.IsNone) personPart = workbookPart.AddNewPart(ExcelPartKind.WorkbookPeople);
                    targetList = personPart.Root;
                    if (targetList.IsNone) {
                        targetList = personPart.SetRootMarkup(Encoding.UTF8.GetBytes("<personList xmlns=\"" + ThreadedCommentsNamespace + "\"/>"));
                    }
                }
                OfficeXmlNode copy = sourcePerson.Clone();
                copy.SetAttribute("id", targetId);
                copy = targetList.Append(copy);
                existing.Add(targetId, copy);
            }
            if (targetList.Exists) personPart.SaveRoot();
            return result;
        }

        private static bool SamePerson(OfficeXmlNode target, OfficeXmlNode source) {
            OfficeXmlNode normalized = target.Clone();
            normalized.SetAttribute("id", source.Attribute("id"));
            // A person copied into another list can be written with another prefix for the same namespace.
            return Xlsb.Projection.XlsbProjectionXmlComparer.SameContent(normalized, source);
        }

        private static string CreateCopiedPersonId(string originalId, string? personXml, int salt) {
            string input = "OfficeIMO copied person\n" + originalId.ToUpperInvariant() + "\n" + personXml + "\n" + salt.ToString(CultureInfo.InvariantCulture);
            using SHA256 hash = SHA256.Create();
            byte[] digest = hash.ComputeHash(Encoding.UTF8.GetBytes(input));
            var guidBytes = new byte[16];
            Array.Copy(digest, guidBytes, guidBytes.Length);
            return "{" + new Guid(guidBytes).ToString().ToUpperInvariant() + "}";
        }

        /// <summary>
        /// Clones a related-part graph into a target container. Each source part is copied once
        /// per operation; later references to it share the copy, mirroring the source graph.
        /// Child relationship ids are kept because every copied part starts with no relationships.
        /// </summary>
        private sealed class RelatedPartCloner {
            private readonly Dictionary<ExcelPartRef, ExcelPartRef> _copied = new Dictionary<ExcelPartRef, ExcelPartRef>();

            internal ExcelPartRef Clone(ExcelPartRef sourcePart, ExcelPartRef owner, string? relationshipId) {
                if (_copied.TryGetValue(sourcePart, out ExcelPartRef existing)) {
                    owner.AddRelatedPart(existing, relationshipId);
                    return existing;
                }

                ExcelPartRef targetPart = owner.AddPartLike(sourcePart, relationshipId);
                _copied.Add(sourcePart, targetPart);
                CopyPartData(sourcePart, targetPart);

                foreach ((string id, Uri target, bool isExternal) in sourcePart.Hyperlinks().ToList()) {
                    targetPart.AddHyperlink(target, isExternal, id);
                }

                foreach ((string id, string type, Uri target) in sourcePart.ExternalRelationships().ToList()) {
                    targetPart.AddExternalReference(type, target, id);
                }

                foreach ((string id, ExcelPartRef child) in sourcePart.Parts.ToList()) {
                    Clone(child, targetPart, id);
                }

                return targetPart;
            }

            private static void CopyPartData(ExcelPartRef sourcePart, ExcelPartRef targetPart) {
                if (sourcePart.Kind == ExcelPartKind.Worksheet && ExcelSheet.TryGetLoadedGrid(sourcePart, out ExcelWorksheetGrid grid)) {
                    using Stream output = targetPart.OpenWrite();
                    ExcelSheet.WriteWorksheet(grid, output);
                    return;
                }
                // A loaded root may hold edits that were never written back to the part stream.
                if (sourcePart.TrySaveLoadedRootTo(targetPart)) {
                    return;
                }

                using Stream sourceStream = sourcePart.OpenRead();
                targetPart.Feed(sourceStream);
            }
        }
    }
}
