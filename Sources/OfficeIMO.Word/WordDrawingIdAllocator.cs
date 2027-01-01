using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Word {
    /// <summary>Allocates document-scoped non-visual DrawingML identifiers and the numbers in watermark shape names.</summary>
    internal static class WordDrawingIdAllocator {
        // Larger numbers in a file are left out of the count, so that it can always go on.
        private const long HighestWatermarkNumber = 1_000_000_000_000_000_000;
        private static readonly ConditionalWeakTable<WordPackageModel, ReservationState> OwnedReservations = new();

        internal static void ReassignOwned(WordPackageModel model, OfficeXmlNode detachedRoot, bool reassignTypedCompatibilityDrawings = false) {
            RenumberWatermarks(model, detachedRoot, reassignTypedCompatibilityDrawings);
            OfficeXmlNode[] drawings = WordFieldInventory.EnumerateFieldContent(detachedRoot,
                    reserveInactiveCompatibilityIds: reassignTypedCompatibilityDrawings)
                .Where(IsDrawingIdentifier).ToArray();
            if (drawings.Length == 0) return;

            uint next = ReserveOwned(model, (uint)drawings.Length);
            foreach (OfficeXmlNode drawing in drawings) {
                drawing.SetAttribute("id", OfficeXmlViewValues.Format(next++));
            }
        }

        /// <summary>
        /// Gives every watermark shape in new content a number the document doesn't use yet. Word keeps a watermark's name
        /// on one shape only, and its Remove Watermark command misses the others. The first watermark keeps its number.
        /// </summary>
        private static void RenumberWatermarks(WordPackageModel model, OfficeXmlNode root, bool inactiveBranches) {
            OfficeXmlNode[] shapes = WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: inactiveBranches)
                .Where(node => WatermarkNumberStart(node) > 0).ToArray();
            if (shapes.Length == 0) return;
            ReservationState reservation = OwnedReservations.GetValue(model, Seed);
            lock (reservation.SyncRoot) {
                Refresh(model, reservation);
                foreach (OfficeXmlNode shape in shapes) {
                    long number = reservation.HighestWatermark > 0 ? reservation.HighestWatermark + 1 : Math.Max(1, WatermarkNumber(shape));
                    reservation.HighestWatermark = number;
                    shape.SetAttribute("id", shape.Attribute("id")!.Substring(0, WatermarkNumberStart(shape)) + number.ToString(CultureInfo.InvariantCulture));
                }
            }
        }

        /// <summary>Where the number starts in names such as <c>PowerPlusWaterMarkObject357476642</c> and <c>WordPictureWatermark1</c>, or 0.</summary>
        private static int WatermarkNumberStart(OfficeXmlNode node) {
            if (!node.Is(WordXml.V, "shape") || node.Attribute("id") is not { } name) return 0;
            int start = name.Length;
            while (start > 0 && name[start - 1] is >= '0' and <= '9') start--;
            return start < name.Length && name.IndexOf("WaterMark", 0, start, StringComparison.OrdinalIgnoreCase) >= 0 ? start : 0;
        }

        private static long WatermarkNumber(OfficeXmlNode node) =>
            WatermarkNumberStart(node) is > 0 and int start && long.TryParse(node.Attribute("id")!.Substring(start), NumberStyles.None,
                CultureInfo.InvariantCulture, out long number) && number < HighestWatermarkNumber ? number : 0;

        // Word numbers the shapes of inline objects from 1025 on.
        private const string ObjectShapePrefix = "_x0000_i";
        private const long FirstObjectShape = 1025;

        /// <summary>A shape id such as <c>_x0000_i1025</c> that no object in the document has.</summary>
        internal static string ReserveObjectShape(WordDocument document) {
            WordPackageModel model = document.Model;
            ReservationState reservation = OwnedReservations.GetValue(model, Seed);
            lock (reservation.SyncRoot) {
                Refresh(model, reservation);
                reservation.HighestObjectShape = Math.Max(FirstObjectShape, reservation.HighestObjectShape + 1);
                return ObjectShapePrefix + reservation.HighestObjectShape.ToString(CultureInfo.InvariantCulture);
            }
        }

        private static long ObjectShapeNumber(OfficeXmlNode node) =>
            node.Is(WordXml.V, "shape") && node.Attribute("id") is { } id && id.StartsWith(ObjectShapePrefix, StringComparison.Ordinal) &&
            long.TryParse(id.Substring(ObjectShapePrefix.Length), NumberStyles.None, CultureInfo.InvariantCulture, out long number) &&
            number < int.MaxValue / 2 ? number : 0;

        private static void Refresh(WordPackageModel model, ReservationState reservation) {
            // A rescan picks up ids written outside the allocator and keeps the ones handed out to content the
            // package doesn't hold yet, such as an image in a table that isn't attached.
            if (reservation.Seeded) return;
            ReservationState current = Seed(model);
            reservation.HighestReserved = Math.Max(reservation.HighestReserved, current.HighestReserved);
            reservation.HighestWatermark = Math.Max(reservation.HighestWatermark, current.HighestWatermark);
            reservation.HighestObjectShape = Math.Max(reservation.HighestObjectShape, current.HighestObjectShape);
            reservation.Seeded = true;
        }

        private static uint ReserveOwned(WordPackageModel model, uint count) {
            if (count == 0U) throw new ArgumentOutOfRangeException(nameof(count));
            ReservationState reservation = OwnedReservations.GetValue(model, Seed);
            lock (reservation.SyncRoot) {
                Refresh(model, reservation);
                if (reservation.HighestReserved > uint.MaxValue - count)
                    throw new InvalidOperationException("The document has exhausted the available DrawingML identifier range.");
                uint first = reservation.HighestReserved + 1U;
                reservation.HighestReserved += count;
                return first;
            }
        }

        internal static void Reassign(WordDocument document, OfficeXmlNode root) {
            RenumberWatermarks(document.Model, root, inactiveBranches: true);
            OfficeXmlNode[] drawings = WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true)
                .Where(IsDrawingIdentifier).ToArray();
            if (drawings.Length == 0) return;
            uint next = Reserve(document, (uint)drawings.Length);
            foreach (OfficeXmlNode drawing in drawings) drawing.SetAttribute("id", OfficeXmlViewValues.Format(next++));
        }

        private static ReservationState Seed(WordPackageModel model) {
            uint largest = 0U;
            long watermark = 0, objectShape = 0;
            Accumulate(new OfficeXmlNode(model.Document, model.Document.Root));
            string[] stories = { "header", "footer", "footnotes", "endnotes", "comments", "numbering" };
            foreach (string name in WordOwnedSave.RelatedParts(model, stories.Select(story =>
                         OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + story).ToArray())) {
                OfficeXmlTree tree = model.Package.GetXml(name);
                Accumulate(new OfficeXmlNode(tree, tree.Root));
            }
            return new ReservationState { HighestReserved = largest, HighestWatermark = watermark, HighestObjectShape = objectShape, Seeded = true };

            void Accumulate(OfficeXmlNode root) {
                foreach (OfficeXmlNode child in WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true)) {
                    if (IsDrawingIdentifier(child) && child.UInt32Attribute("id") is uint id && id > largest) largest = id;
                    watermark = Math.Max(watermark, WatermarkNumber(child));
                    objectShape = Math.Max(objectShape, ObjectShapeNumber(child));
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
            internal long HighestWatermark { get; set; }
            internal long HighestObjectShape { get; set; }
            internal bool Seeded { get; set; }
        }
    }
}
