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
            if (sourceNumbering.IsNone || target.Main?.Root.Tree is not { } tree) return;
            CarriedNumberingState.Remove(tree);
            CarriedNumberingState.Add(tree, new CarriedNumbering(sourceNumbering, () => document.GetNumberingNode(create: true)));
        }

        /// <summary>The list definitions copied into the redline from the source so far, in the order they were copied.</summary>
        private static IReadOnlyList<OfficeXmlNode> CarriedNumberingDefinitions(WordPackageView target) =>
            target.Main?.Root.Tree is { } tree && CarriedNumberingState.TryGetValue(tree, out CarriedNumbering? state) ? state.Definitions : Array.Empty<OfficeXmlNode>();

        private static void FinishCarryingNumbering(WordPackageView target) {
            if (target.Main?.Root.Tree is { } tree) CarriedNumberingState.Remove(tree);
        }

        /// <summary>
        /// True when the redline defines the list <paramref name="numId"/>: the target had it, or the source's definition was
        /// copied in now. False when neither document defines it.
        /// </summary>
        private static bool CarryNumbering(WordPackageView targetDocument, string numId) {
            if (TargetDefinesNumbering(targetDocument, numId)) return true;
            return targetDocument.Main?.Root.Tree is { } tree && CarriedNumberingState.TryGetValue(tree, out CarriedNumbering? state) && state.Carry(numId);
        }

        private sealed class CarriedNumbering {
            private readonly OfficeXmlNode _source;
            private readonly Func<OfficeXmlNode> _targetRoot;
            private readonly Dictionary<string, bool> _carried = new(StringComparer.Ordinal);

            internal List<OfficeXmlNode> Definitions { get; } = new();

            internal CarriedNumbering(OfficeXmlNode source, Func<OfficeXmlNode> targetRoot) {
                _source = source;
                _targetRoot = targetRoot;
            }

            internal bool Carry(string numId) {
                if (_carried.TryGetValue(numId, out bool known)) return known;
                bool carried = Copy(numId);
                _carried.Add(numId, carried);
                return carried;
            }

            private bool Copy(string numId) {
                OfficeXmlNode num = _source.Children(W, "num").ToList().FirstOrDefault(node => node.Attribute(W, "numId") == numId);
                string? abstractId = num.Child(W, "abstractNumId").Attribute(W, "val");
                OfficeXmlNode abstractNum = abstractId == null ? default
                    : _source.Children(W, "abstractNum").ToList().FirstOrDefault(node => node.Attribute(W, "abstractNumId") == abstractId);
                if (num.IsNone || abstractNum.IsNone) return false;

                OfficeXmlNode root = _targetRoot();
                if (root.IsNone) return false;
                // The definition may use attributes of later Word versions, which the redline's part must declare too.
                WordDocumentMerge.MergeOwnedNamespaces(_source, root);
                List<OfficeXmlNode> children = root.Children().ToList();
                if (children.Any(child => child.Is(W, "num") && child.Attribute(W, "numId") == numId)) return true;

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
                OfficeXmlNode firstList = children.FirstOrDefault(child => child.Is(W, "num") || child.Is(W, "numIdMacAtCleanup"));
                root.InsertBefore(abstractCopy, firstList);
                Definitions.Add(abstractCopy);

                OfficeXmlNode numCopy = ImportWordDiffElement(root, num);
                numCopy.Child(W, "abstractNumId").SetAttribute(W, "val", newAbstractId);
                foreach (OfficeXmlNode bullet in numCopy.DescendantElements(W, "lvlPicBulletId").ToList()) bullet.Remove();
                root.InsertBefore(numCopy, children.FirstOrDefault(child => child.Is(W, "numIdMacAtCleanup")));
                return true;
            }
        }
    }
}
