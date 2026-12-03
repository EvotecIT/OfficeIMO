using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Runtime.CompilerServices;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using Wpg = DocumentFormat.OpenXml.Office2010.Word.DrawingGroup;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;

namespace OfficeIMO.Word {
    /// <summary>Allocates document-scoped non-visual DrawingML identifiers.</summary>
    internal static class WordDrawingIdAllocator {
        private static readonly ConditionalWeakTable<WordprocessingDocument, ReservationState> _reservations = new();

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
            return document._ownedModel is { } model ? ReserveOwned(model, count) : Reserve(document._wordprocessingDocument, count);
        }

        /// <summary>Keeps reservations for detached drawings when the SDK opens the package.</summary>
        internal static void BindSdkPackage(WordPackageModel model, WordprocessingDocument document) {
            if (!OwnedReservations.TryGetValue(model, out ReservationState? owned)) return;
            ReservationState sdk = _reservations.GetValue(document, _ => owned);
            if (ReferenceEquals(sdk, owned)) return;

            uint highest;
            lock (owned.SyncRoot) highest = owned.HighestReserved;
            lock (sdk.SyncRoot) sdk.HighestReserved = Math.Max(sdk.HighestReserved, highest);
        }

        internal static uint Reserve(WordprocessingDocument document, uint count = 1U) {
            ArgumentNullException.ThrowIfNull(document);
            if (count == 0U) throw new ArgumentOutOfRangeException(nameof(count));

            ReservationState state = _reservations.GetOrCreateValue(document);
            lock (state.SyncRoot) {
                // The package is scanned once, so ids already present are never reused; later reservations continue
                // from the highest id handed out. Import paths invalidate the state to pick up ids they bring in.
                if (!state.Seeded) {
                    state.HighestReserved = Math.Max(FindPackageMaximum(document.MainDocumentPart, state), state.HighestReserved);
                    state.Seeded = true;
                }
                uint max = state.HighestReserved;
                if (max > uint.MaxValue - count) {
                    throw new InvalidOperationException("The document has exhausted the available DrawingML identifier range.");
                }

                uint first = max + 1U;
                state.HighestReserved = max + count;
                return first;
            }
        }

        internal static uint Reserve(MainDocumentPart mainPart, uint count = 1U) {
            ArgumentNullException.ThrowIfNull(mainPart);
            if (mainPart.OpenXmlPackage is not WordprocessingDocument document) {
                throw new InvalidOperationException("The main document part is not attached to a Wordprocessing document.");
            }
            return Reserve(document, count);
        }

        /// <summary>Makes the next reservation rescan the owned package for ids added outside the allocator.</summary>
        internal static void Invalidate(WordPackageModel model) {
            if (!OwnedReservations.TryGetValue(model, out ReservationState? state)) return;
            lock (state.SyncRoot) state.Seeded = false;
        }

        /// <summary>Makes the next reservation rescan the package for ids added outside the allocator.</summary>
        internal static void Invalidate(WordprocessingDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            if (!_reservations.TryGetValue(document, out ReservationState? state)) return;
            lock (state.SyncRoot) {
                state.Seeded = false;
                state.PartsWithoutIds.Clear();
            }
        }

        internal static void Reassign(WordDocument document, OpenXmlElement root) {
            ArgumentNullException.ThrowIfNull(document);
            Reassign(document._wordprocessingDocument, root);
        }

        internal static void Reassign(WordprocessingDocument document, OpenXmlElement root) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(root);

            OpenXmlElement[] elements = root.Descendants().Where(IsTracked).ToArray();
            if (elements.Length == 0) return;

            uint next = Reserve(document, checked((uint)elements.Length));
            foreach (OpenXmlElement element in elements) {
                SetId(element, next++);
            }
        }

        private static uint FindPackageMaximum(MainDocumentPart? mainPart, ReservationState state) {
            uint max = 0U;
            UpdateMax(mainPart?.Document, ref max);
            if (mainPart == null) return max;

            foreach (HeaderPart headerPart in mainPart.HeaderParts) UpdateMax(headerPart, state, ref max);
            foreach (FooterPart footerPart in mainPart.FooterParts) UpdateMax(footerPart, state, ref max);
            UpdateMax(mainPart.FootnotesPart, state, ref max);
            UpdateMax(mainPart.EndnotesPart, state, ref max);
            UpdateMax(mainPart.WordprocessingCommentsPart, state, ref max);
            return max;
        }

        // A part nobody has loaded yet is parsed only when its markup can hold a drawing id at all, so a new document's
        // notes and comments stay unparsed. A part found without any is remembered until it is loaded or the state is
        // invalidated, so rescans of a shared package don't read it again.
        private static void UpdateMax(OpenXmlPart? part, ReservationState state, ref uint max) {
            if (part == null) return;
            if (!part.IsRootElementLoaded) {
                if (state.PartsWithoutIds.Contains(part)) return;
                if (!MayHoldDrawingIds(part)) {
                    state.PartsWithoutIds.Add(part);
                    return;
                }
            }
            state.PartsWithoutIds.Remove(part);
            UpdateMax(part.RootElement, ref max);
        }

        private static readonly byte[] DocPrName = System.Text.Encoding.ASCII.GetBytes("docPr");
        private static readonly byte[] CNvPrName = System.Text.Encoding.ASCII.GetBytes("cNvPr");

        // Reads the part in chunks, keeping the last bytes of each so a name split between two chunks is still found.
        private static bool MayHoldDrawingIds(OpenXmlPart part) {
            const int Carry = 4; // one byte less than the names searched for
            byte[] buffer = new byte[81920];
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            int kept = 0;
            bool first = true;
            while (true) {
                int read = stream.Read(buffer, kept, buffer.Length - kept);
                if (read <= 0) return false;
                int length = kept + read;
                if (first) {
                    first = false;
                    // Element names are searched as UTF-8; a part in another encoding is parsed.
                    if (length >= 2 && (buffer[0] == 0xFF || buffer[0] == 0xFE || buffer[0] == 0x00 || buffer[1] == 0x00)) return true;
                }
                if (IndexOf(buffer, length, DocPrName) >= 0 || IndexOf(buffer, length, CNvPrName) >= 0) return true;
                kept = Math.Min(Carry, length);
                Buffer.BlockCopy(buffer, length - kept, buffer, 0, kept);
            }
        }

        private static int IndexOf(byte[] data, int length, byte[] value) {
#if NET
            return data.AsSpan(0, length).IndexOf(value);
#else
            for (int start = 0; start <= length - value.Length; start++) {
                int offset = 0;
                while (offset < value.Length && data[start + offset] == value[offset]) offset++;
                if (offset == value.Length) return start;
            }
            return -1;
#endif
        }

        private static void UpdateMax(OpenXmlElement? root, ref uint max) {
            if (root == null) return;

            foreach (OpenXmlElement element in root.Descendants()) {
                uint? id = element switch {
                    DW.DocProperties properties => properties.Id?.Value,
                    PIC.NonVisualDrawingProperties properties => properties.Id?.Value,
                    Wpg.NonVisualDrawingProperties properties => properties.Id?.Value,
                    Wps.NonVisualDrawingProperties properties => properties.Id?.Value,
                    _ => null,
                };
                if (id.HasValue && id.Value > max) max = id.Value;
            }
        }

        private static bool IsTracked(OpenXmlElement element) =>
            element is DW.DocProperties or PIC.NonVisualDrawingProperties or
                Wpg.NonVisualDrawingProperties or Wps.NonVisualDrawingProperties;

        private static void SetId(OpenXmlElement element, uint id) {
            switch (element) {
                case DW.DocProperties properties: properties.Id = id; break;
                case PIC.NonVisualDrawingProperties properties: properties.Id = id; break;
                case Wpg.NonVisualDrawingProperties properties: properties.Id = id; break;
                case Wps.NonVisualDrawingProperties properties: properties.Id = id; break;
                default: throw new ArgumentOutOfRangeException(nameof(element));
            }
        }

        private sealed class ReservationState {
            internal object SyncRoot { get; } = new();
            internal uint HighestReserved { get; set; }
            internal bool Seeded { get; set; }
            internal HashSet<OpenXmlPart> PartsWithoutIds { get; } = new();
        }
    }
}
