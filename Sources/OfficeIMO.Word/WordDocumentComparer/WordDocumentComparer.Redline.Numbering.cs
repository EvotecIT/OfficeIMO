using System.Globalization;
using System.Runtime.CompilerServices;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Lists of the source that the target doesn't define. A deleted list paragraph keeps its number in Word's compare, so
    // the list definition it uses is copied into the redline's numbering part instead of the paragraph losing its number.
    public static partial class WordDocumentComparer {
        private static readonly ConditionalWeakTable<OfficeXmlTree, CarriedNumbering> CarriedNumberingState = new();

        /// <summary>Starts carrying the source's list definitions into <paramref name="document"/>, the redline being written.</summary>
        private static void BeginCarryingNumbering(WordPackageView source, WordPackageView target, WordDocument document) {
            OfficeXmlNode sourceNumbering = source.Main?.FirstPart(WordPackageView.NumberingRelationshipType)?.RootNamed(W, "numbering") ?? default;
            if (target.Main?.Root.Tree is not { } tree) return;
            CarriedNumberingState.Remove(tree);
            CarriedNumberingState.Add(tree, new CarriedNumbering(sourceNumbering, () => document.GetNumberingNode(create: true)));
        }

        /// <summary>The list definitions copied into the redline from the source so far, in the order they were copied.</summary>
        private static IReadOnlyList<OfficeXmlNode> CarriedNumberingDefinitions(WordPackageView target) =>
            target.Main?.Root.Tree is { } tree && CarriedNumberingState.TryGetValue(tree, out CarriedNumbering? state) ? state.Definitions : Array.Empty<OfficeXmlNode>();

        private static void FinishCarryingNumbering(WordPackageView target) {
            if (target.Main?.Root.Tree is { } tree) CarriedNumberingState.Remove(tree);
        }

        private static CarriedNumbering? NumberingCarriedInto(WordPackageView? target) =>
            target?.Main?.Root.Tree is { } tree && CarriedNumberingState.TryGetValue(tree, out CarriedNumbering? state) ? state : null;

        /// <summary>
        /// The number the source's list <paramref name="numId"/> has in the redline: the same when the target has that list too
        /// or doesn't use the number, or another when the target uses the number for a different list. The source's definition
        /// is copied in when it is missing. Null when the source doesn't define the list.
        /// </summary>
        private static string? CarryNumbering(WordPackageView targetDocument, string numId) => NumberingCarriedInto(targetDocument)?.Carry(numId);

        /// <summary>Points properties taken from the source at their list in the redline, or drops a list the source doesn't define.</summary>
        private static void CarryNumberingReference(CarriedNumbering? carried, OfficeXmlNode properties) {
            OfficeXmlNode numbering = properties.Child(W, "numPr"), number = numbering.Child(W, "numId");
            if (number.Attribute(W, "val") is not { } numId) return;
            if (carried?.Carry(numId) is not { } redlineId) numbering.Remove();
            else if (redlineId != numId) number.SetAttribute(W, "val", redlineId);
        }

        /// <summary>Whether the target uses the number of the source's list for a different list.</summary>
        private static bool NamesAnotherList(OfficeXmlNode sourceProperties, OfficeXmlNode targetProperties) =>
            sourceProperties.Child(W, "numPr").Child(W, "numId").Attribute(W, "val") is { } numId &&
            targetProperties.Child(W, "numPr").Child(W, "numId").Attribute(W, "val") == numId &&
            NumberingCarriedInto(WordPackageView.OwnedPartContaining(targetProperties)?.Package)?.Carry(numId) is { } redlineId && redlineId != numId;

        /// <summary>
        /// Records the list of a paragraph that stays when both documents give it the same list number for different lists: its
        /// properties look unchanged.
        /// </summary>
        private static void TrackKeptList(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options) {
            if (!options.TrackFormattingFindings || !options.CompareEffectiveFormatting || !RedlineStories.IncludesScope(options, WordComparisonScope.Paragraph)) return;
            OfficeXmlNode properties = targetParagraph.Child(W, "pPr");
            if (properties.Child(W, "pPrChange").Exists || properties.Child(W, "rPr").Children().ToList().Any(child =>
                    child.NamespaceId == W && child.LocalName is "ins" or "moveTo")) return;
            if (NamesAnotherList(sourceParagraph.Child(W, "pPr"), properties)) ApplyParagraphFormattingFinding(sourceParagraph, targetParagraph, options);
        }

        private sealed class CarriedNumbering {
            private readonly OfficeXmlNode _source;
            private readonly Func<OfficeXmlNode> _targetRoot;
            private readonly Dictionary<string, string?> _carried = new(StringComparer.Ordinal);
            private readonly Dictionary<string, string> _renumbered = new(StringComparer.Ordinal);

            internal List<OfficeXmlNode> Definitions { get; } = new();

            internal CarriedNumbering(OfficeXmlNode source, Func<OfficeXmlNode> targetRoot) {
                _source = source;
                _targetRoot = targetRoot;
            }

            /// <summary>The list's number in the redline. A number given out here stands for itself.</summary>
            internal string? Carry(string numId) {
                // Zero takes a paragraph out of the list its style gives it.
                if (numId == "0" || _renumbered.ContainsKey(numId)) return numId;
                if (_carried.TryGetValue(numId, out string? known)) return known;
                string? carried = Copy(numId);
                _carried.Add(numId, carried);
                return carried;
            }

            /// <summary>The number the source uses for a list of the redline.</summary>
            internal string SourceNumber(string numId) => _renumbered.TryGetValue(numId, out string? original) ? original : numId;

            /// <summary>The definition with the list's levels, which can be the one of a numbering style that the list's own only names.</summary>
            private static OfficeXmlNode Definition(OfficeXmlNode root, OfficeXmlNode num) {
                List<OfficeXmlNode> definitions = root.Children(W, "abstractNum").ToList();
                OfficeXmlNode definition = num.Child(W, "abstractNumId").Attribute(W, "val") is { } id
                    ? definitions.FirstOrDefault(node => node.Attribute(W, "abstractNumId") == id) : default;
                return definition.Exists ? WordDocumentTraversal.FollowNumberingStyleLink(definition, definitions) : default;
            }

            /// <summary>What a list changes in its definition, such as the number it starts at, level by level.</summary>
            private static string Overrides(OfficeXmlNode num) => GetPropertySetSignature("num",
                num.Children(W, "lvlOverride").ToList().OrderBy(level => level.Attribute(W, "ilvl"), StringComparer.Ordinal).ToList());

            /// <summary>
            /// Whether two definitions are the same list: they share the list id Word gave it, or the levels both have look the
            /// same. Programs that write no ids, or new ones each time, still keep their lists together.
            /// </summary>
            private static bool SameList(OfficeXmlNode source, OfficeXmlNode target) {
                if (source.Child(W, "nsid").Attribute(W, "val") is { } id && target.Child(W, "nsid").Attribute(W, "val") == id) return true;
                List<OfficeXmlNode> sourceLevels = source.Children(W, "lvl").ToList(), targetLevels = target.Children(W, "lvl").ToList();
                if (sourceLevels.Count == 0 || targetLevels.Count == 0) return sourceLevels.Count == targetLevels.Count;
                foreach (OfficeXmlNode level in sourceLevels) {
                    OfficeXmlNode other = targetLevels.FirstOrDefault(node => node.Attribute(W, "ilvl") == level.Attribute(W, "ilvl"));
                    if (other.Exists && GetPropertySetSignature("lvl", level.Children().ToList()) != GetPropertySetSignature("lvl", other.Children().ToList())) return false;
                }
                return true;
            }

            /// <summary>A number no list of either document uses: the one after the highest, or the first free one when there is none after it.</summary>
            private static string UnusedNumber(IEnumerable<OfficeXmlNode> definitions) {
                var used = new HashSet<int> { 0 };
                foreach (OfficeXmlNode num in definitions.Where(node => node.Is(W, "num"))) {
                    if (int.TryParse(num.Attribute(W, "numId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id)) used.Add(id);
                }
                int number = used.Max();
                if (number < int.MaxValue) number++;
                else for (number = 1; used.Contains(number);) number++;
                return number.ToString(CultureInfo.InvariantCulture);
            }

            private string? Copy(string numId) {
                OfficeXmlNode num = _source.Children(W, "num").ToList().FirstOrDefault(node => node.Attribute(W, "numId") == numId);
                OfficeXmlNode abstractNum = Definition(_source, num);
                if (num.IsNone || abstractNum.IsNone) return null;

                OfficeXmlNode root = _targetRoot();
                if (root.IsNone) return null;
                // The definition may use attributes of later Word versions, which the redline's part must declare too.
                WordDocumentMerge.MergeOwnedNamespaces(_source, root);
                List<OfficeXmlNode> children = root.Children().ToList();
                string redlineId = numId;
                OfficeXmlNode existing = children.FirstOrDefault(child => child.Is(W, "num") && child.Attribute(W, "numId") == numId);
                if (existing.Exists) {
                    if (Overrides(num) == Overrides(existing) && SameList(abstractNum, Definition(root, existing))) return numId;
                    redlineId = UnusedNumber(children.Concat(_source.Children().ToList()));
                    _renumbered.Add(redlineId, numId);
                }

                int nextAbstractId = 0;
                foreach (OfficeXmlNode child in children.Where(child => child.Is(W, "abstractNum"))) {
                    if (int.TryParse(child.Attribute(W, "abstractNumId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id >= nextAbstractId) {
                        nextAbstractId = id + 1;
                    }
                }
                string newAbstractId = nextAbstractId.ToString(CultureInfo.InvariantCulture);

                // Definitions go before the lists that use them, as the schema orders them.
                OfficeXmlNode abstractCopy = ImportWordDiffElement(root, abstractNum);
                abstractCopy.SetAttribute(W, "abstractNumId", newAbstractId);
                // A picture bullet names a picture of the source's numbering part, and two definitions with one list id
                // would be read as one list.
                foreach (OfficeXmlNode bullet in abstractCopy.DescendantElements(W, "lvlPicBulletId").ToList()) bullet.Remove();
                string? nsid = abstractCopy.Child(W, "nsid").Attribute(W, "val");
                if (nsid != null && children.Any(child => child.Is(W, "abstractNum") && child.Child(W, "nsid").Attribute(W, "val") == nsid)) {
                    abstractCopy.Child(W, "nsid").Remove();
                }
                // The copy is a list of its own: a numbering style of the redline has its own definition.
                abstractCopy.Child(W, "styleLink").Remove();
                OfficeXmlNode firstList = children.FirstOrDefault(child => child.Is(W, "num") || child.Is(W, "numIdMacAtCleanup"));
                root.InsertBefore(abstractCopy, firstList);
                Definitions.Add(abstractCopy);

                OfficeXmlNode numCopy = ImportWordDiffElement(root, num);
                numCopy.SetAttribute(W, "numId", redlineId);
                numCopy.Child(W, "abstractNumId").SetAttribute(W, "val", newAbstractId);
                foreach (OfficeXmlNode bullet in numCopy.DescendantElements(W, "lvlPicBulletId").ToList()) bullet.Remove();
                root.InsertBefore(numCopy, children.FirstOrDefault(child => child.Is(W, "numIdMacAtCleanup")));
                return redlineId;
            }
        }
    }
}
