using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word {
    /// <summary>Allocates document-scoped non-visual DrawingML identifiers.</summary>
    internal static class WordDrawingIdAllocator {
        private static readonly ConditionalWeakTable<WordPackageModel, ReservationState> OwnedReservations = new();

        internal static void ReassignOwned(WordPackageModel model, OfficeXmlNode detachedRoot, bool reassignTypedCompatibilityDrawings = false) {
            OfficeXmlNode[] drawings = WordFieldInventory.EnumerateFieldContent(detachedRoot,
                    reserveInactiveCompatibilityIds: reassignTypedCompatibilityDrawings)
                .Where(IsDrawingIdentifier).ToArray();
            if (drawings.Length == 0) return;

            uint next = ReserveOwned(model, (uint)drawings.Length);
            foreach (OfficeXmlNode drawing in drawings) {
                drawing.SetAttribute("id", OfficeXmlViewValues.Format(next++));
            }
        }

        private static uint ReserveOwned(WordPackageModel model, uint count) {
            if (count == 0U) throw new ArgumentOutOfRangeException(nameof(count));
            ReservationState reservation = OwnedReservations.GetValue(model, Seed);
            lock (reservation.SyncRoot) {
                // A rescan picks up ids written outside the allocator and keeps the ones handed out to content the
                // package doesn't hold yet, such as an image in a table that isn't attached.
                if (!reservation.Seeded) {
                    reservation.HighestReserved = Math.Max(reservation.HighestReserved, Seed(model).HighestReserved);
                    reservation.Seeded = true;
                }
                if (reservation.HighestReserved > uint.MaxValue - count)
                    throw new InvalidOperationException("The document has exhausted the available DrawingML identifier range.");
                uint first = reservation.HighestReserved + 1U;
                reservation.HighestReserved += count;
                return first;
            }
        }

        internal static void Reassign(WordDocument document, OfficeXmlNode root) {
            OfficeXmlNode[] drawings = WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true)
                .Where(IsDrawingIdentifier).ToArray();
            if (drawings.Length == 0) return;
            uint next = Reserve(document, (uint)drawings.Length);
            foreach (OfficeXmlNode drawing in drawings) drawing.SetAttribute("id", OfficeXmlViewValues.Format(next++));
        }

        private static ReservationState Seed(WordPackageModel model) {
            uint largest = 0U;
            Accumulate(new OfficeXmlNode(model.Document, model.Document.Root));
            string[] stories = { "header", "footer", "footnotes", "endnotes", "comments" };
            foreach (string name in WordOwnedSave.RelatedParts(model, stories.Select(story =>
                         OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + story).ToArray())) {
                OfficeXmlTree tree = model.Package.GetXml(name);
                Accumulate(new OfficeXmlNode(tree, tree.Root));
            }
            return new ReservationState { HighestReserved = largest, Seeded = true };

            void Accumulate(OfficeXmlNode root) {
                foreach (OfficeXmlNode child in WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true)) {
                    if (IsDrawingIdentifier(child) && child.UInt32Attribute("id") is uint id && id > largest) largest = id;
                }
            }
        }

        private static bool IsDrawingIdentifier(OfficeXmlNode node) {
            bool identifier = node.Is(OfficeXmlNamespaces.WordprocessingDrawing, "docPr") || node.LocalName == "cNvPr" &&
                (node.NamespaceId == OfficeXmlNamespaces.Picture || node.NamespaceUri is WordAlternateContentResolver.WordprocessingShapeNamespaceUri or
                    "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup");
            if (!identifier) return false;

            // Both compatibility branches can hold drawings. Markup under a vendor wrapper does not declare drawing IDs.
            for (OfficeXmlNode parent = node.Parent; parent.Exists; parent = parent.Parent) {
                if (parent.LocalName == "extLst" ||
                    parent.NamespaceId != OfficeXmlNamespaces.Picture && !WordXml.IsWordStoryMarkup(parent)) return false;
            }
            return true;
        }

        internal static uint Reserve(WordDocument document, uint count = 1U) {
            ArgumentNullException.ThrowIfNull(document);
            return ReserveOwned(document.Model, count);
        }

        /// <summary>Makes the next reservation rescan the owned package for ids added outside the allocator.</summary>
        internal static void Invalidate(WordPackageModel model) {
            if (!OwnedReservations.TryGetValue(model, out ReservationState? state)) return;
            lock (state.SyncRoot) state.Seeded = false;
        }

        private sealed class ReservationState {
            internal object SyncRoot { get; } = new();
            internal uint HighestReserved { get; set; }
            internal bool Seeded { get; set; }
        }
    }
}
