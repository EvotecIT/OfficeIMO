namespace OfficeIMO.Drawing;

internal sealed partial class OfficeOpenTypeSubstitution {
    private int ReadMarkFilteringSet(int lookup, int subtableCount, ushort flags) {
        if ((flags & 0x10) == 0) return -1;
        int offset = lookup + 6 + subtableCount * 2;
        Ensure(offset, 2);
        return _reader.ReadUInt16(offset);
    }

    private void ApplyIndependentlyFilteredLookup(List<GlyphToken> glyphs, ArabicFeatureLookup feature, ScriptShapingContext context, int sourceIndex = -1, int sourceLimit = int.MaxValue) {
        if (!feature.RequiresGlyphFiltering && !context.HasVariationSelectors) {
            ApplyFeatureLookup(glyphs, feature, context, sourceIndex, sourceLimit);
            return;
        }
        int lookup = Relative(_lookupList, _reader.ReadUInt16(_lookupList + 2 + feature.LookupIndex * 2), 6);
        ushort flags = _reader.ReadUInt16(lookup + 2);
        int set = ReadMarkFilteringSet(lookup, _reader.ReadUInt16(lookup + 4), flags);
        var view = new LookupView(glyphs, flags, set, context.Filter, context.CancellationToken, ref context.Operations);
        ApplyFeatureLookup(view.Glyphs, feature, context, sourceIndex, sourceLimit, view);
        view.CopyTo(glyphs, ref context.Operations);
    }

    private void ApplyFeatureLookup(List<GlyphToken> glyphs, ArabicFeatureLookup feature, ScriptShapingContext context,
        int sourceIndex, int sourceLimit, LookupView? view = null) {
        if (sourceIndex < 0) {
            ApplyLookup(glyphs, feature.LookupIndex, feature.Value, context.CancellationToken, ref context.Operations, view, sourceLimit);
            return;
        }
        int target = glyphs.FindIndex(glyph => glyph.TextIndex == sourceIndex);
        if (target >= 0)
            ApplyLookupAt(glyphs, target, feature.LookupIndex, feature.Value, context.CancellationToken, ref context.Operations, 0, view: view);
    }

    /// <summary>Keeps glyphs that a contextual lookup skips available to its nested lookups.</summary>
    private sealed class LookupView {
        private const int FilteringFlags = 0xFF1E;
        private sealed class Cell {
            internal GlyphToken Token;
            internal Cell(GlyphToken token) { Token = token; }
        }

        private readonly List<Cell> _full;
        private readonly List<Cell> _visible;
        private readonly ushort _flags;
        private readonly int _markSet;
        private readonly OfficeOpenTypeGlyphFilter _filter;
        private readonly LookupView? _parent;
        private readonly ContextSlots? _parentSlots;

        internal List<GlyphToken> Glyphs { get; }

        internal LookupView(List<GlyphToken> glyphs, ushort flags, int set, OfficeOpenTypeGlyphFilter filter,
            CancellationToken cancellationToken, ref int operations)
            : this(MakeCells(glyphs, ref operations), flags, set, filter, null, null, null, cancellationToken, ref operations) { }

        private LookupView(List<Cell> full, ushort flags, int set, OfficeOpenTypeGlyphFilter filter, LookupView? parent,
            ContextSlots? parentSlots, Cell? selected, CancellationToken cancellationToken, ref int operations) {
            _full = full;
            _flags = flags;
            _markSet = set;
            _filter = filter;
            _parent = parent;
            _parentSlots = parentSlots;
            _visible = new List<Cell>(full.Count);
            Glyphs = new List<GlyphToken>(full.Count);
            int count = operations;
            Action charge = () => ChargeOperations(ref count, 1);
            foreach (Cell cell in full) {
                cancellationToken.ThrowIfCancellationRequested();
                // A nested lookup tests the current glyph selected by its parent.
                // Its flags apply to other input, backtrack and lookahead glyphs.
                if (cell != selected && (OfficeTextElements.IsVariationSelector(cell.Token.Scalar) ||
                    filter.IsIgnored(cell.Token, flags, set, charge))) continue;
                _visible.Add(cell);
                Glyphs.Add(cell.Token);
            }
            operations = count;
        }

        private static List<Cell> MakeCells(List<GlyphToken> glyphs, ref int operations) {
            ChargeOperations(ref operations, glyphs.Count);
            var cells = new List<Cell>(glyphs.Count);
            object identity = new object();
            for (int index = 0; index < glyphs.Count; index++) cells.Add(new Cell(glyphs[index].WithLookupOrder(index, identity)));
            return cells;
        }

        // Preserve the full-buffer cursor across a change in glyph-class visibility.
        // Rebuild after the completed match, while its contextual slots are still stable
        // during execution of the nested records.
        internal int RefreshVisibility(int index, bool after, CancellationToken cancellationToken, ref int operations) {
            if ((_flags & FilteringFlags) == 0) return after ? index + 1 : index;
            SyncCells(ref operations);
            Cell boundary = _visible[index];
            _visible.Clear();
            Glyphs.Clear();
            int cursor = 0;
            int inspections = 0;
            Action charge = () => ChargeOperations(ref inspections, 1);
            foreach (Cell cell in _full) {
                cancellationToken.ThrowIfCancellationRequested();
                bool visible = !OfficeTextElements.IsVariationSelector(cell.Token.Scalar) &&
                    !_filter.IsIgnored(cell.Token, _flags, _markSet, charge);
                if (cell == boundary) cursor = Glyphs.Count + (after && visible ? 1 : 0);
                if (!visible) continue;
                _visible.Add(cell);
                Glyphs.Add(cell.Token);
            }
            ChargeOperations(ref operations, checked(_full.Count + inspections));
            return cursor;
        }

        internal bool NeedsSeparateFilter(ushort flags, int set) =>
            (_flags & FilteringFlags) != 0 || (flags & FilteringFlags) != 0 || _markSet != set;

        internal LookupView Refilter(int index, ushort flags, int set, ContextSlots? slots,
            CancellationToken cancellationToken, ref int operations, out int target) {
            SyncCells(ref operations);
            Cell selected = _visible[index];
            var child = new LookupView(_full, flags, set, _filter, this, slots, selected, cancellationToken, ref operations);
            ChargeOperations(ref operations, child._visible.Count);
            target = child._visible.IndexOf(selected);
            return child;
        }

        internal void Replace(int index, int removed, int added, ref int operations) {
            if (removed == added) return;
            if (removed == 1) {
                ChargeOperations(ref operations, _full.Count + added);
                var inserted = new Cell[added - 1];
                for (int extra = 1; extra < added; extra++) inserted[extra - 1] = new Cell(Glyphs[index + extra]);
                Cell anchor = _visible[index];
                _full.InsertRange(_full.IndexOf(anchor) + 1, inserted);
                _visible.InsertRange(index + 1, inserted);
                if (_parent != null) _parent.InsertAfter(anchor, inserted, _parentSlots, ref operations);
                return;
            }
            for (int component = index + removed - 1; component > index; component--) {
                ChargeOperations(ref operations, _full.Count + _visible.Count);
                Cell cell = _visible[component];
                _full.Remove(cell);
                _visible.RemoveAt(component);
                if (_parent != null) _parent.Remove(cell, _parentSlots, ref operations);
            }
        }

        internal void AssociateSkippedMarks(int index, int consumed, ref int operations) {
            GlyphToken ligature = Glyphs[index];
            if (ligature.LigatureIdentity is not LigatureAssociation association) return;
            ChargeOperations(ref operations, checked(_full.Count * 2));
            int first = _full.IndexOf(_visible[index]);
            int last = _full.IndexOf(_visible[index + consumed - 1]);
            object? previousIdentity = Glyphs[index + consumed - 1].LigatureIdentity;
            int nextVisible = index + 1;
            int inspections = 0;
            Action charge = () => ChargeOperations(ref inspections, 1);
            for (int position = first + 1; position < _full.Count; position++) {
                if (position > last && previousIdentity == null) break;
                ChargeOperations(ref operations, 1);
                Cell cell = _full[position];
                int visible = nextVisible < _visible.Count && cell == _visible[nextVisible] ? nextVisible++ : -1;
                if (position <= last && visible >= 0) continue;
                GlyphToken mark = visible >= 0 ? Glyphs[visible] : cell.Token;
                if (_filter.GetGlyphClass(mark.GlyphId, mark.Scalar, mark.LigatureComponentTextIndexes?.Count > 1, charge) != 3) {
                    if (position > last) break;
                    continue;
                }
                // A mark on the consumed final ligature can follow all the matched inputs.
                // Keep unrelated trailing marks and their source ownership intact.
                if (position > last && !ReferenceEquals(mark.LigatureIdentity, previousIdentity) ||
                    !association.TryAssociate(mark, ref operations, out int component)) continue;
                cell.Token = mark.WithLigatureAttachment(ligature, component);
                if (visible >= 0) Glyphs[visible] = cell.Token;
            }
            ChargeOperations(ref operations, inspections);
        }

        private void InsertAfter(Cell anchor, Cell[] inserted, ContextSlots? slots, ref int operations) {
            ChargeOperations(ref operations, _visible.Count + inserted.Length);
            int index = _visible.IndexOf(anchor);
            if (index >= 0) {
                _visible.InsertRange(index + 1, inserted);
                Glyphs.InsertRange(index + 1, Array.ConvertAll(inserted, cell => cell.Token));
                slots?.Replace(index, 1, inserted.Length + 1, ref operations);
            }
            if (_parent != null) _parent.InsertAfter(anchor, inserted, _parentSlots, ref operations);
        }

        private void Remove(Cell cell, ContextSlots? slots, ref int operations) {
            ChargeOperations(ref operations, _visible.Count);
            int index = _visible.IndexOf(cell);
            if (index >= 0) {
                _visible.RemoveAt(index);
                Glyphs.RemoveAt(index);
                slots?.Replace(index, 1, 0, ref operations);
            }
            if (_parent != null) _parent.Remove(cell, _parentSlots, ref operations);
        }

        internal void SyncCells(ref int operations) {
            ChargeOperations(ref operations, _visible.Count);
            for (int index = 0; index < _visible.Count; index++) _visible[index].Token = Glyphs[index];
        }

        internal void SyncGlyphs(ref int operations) {
            ChargeOperations(ref operations, _visible.Count);
            for (int index = 0; index < _visible.Count; index++) Glyphs[index] = _visible[index].Token;
        }

        internal void CopyTo(List<GlyphToken> glyphs, ref int operations) {
            SyncCells(ref operations);
            ChargeOperations(ref operations, _full.Count);
            glyphs.Clear();
            foreach (Cell cell in _full) glyphs.Add(cell.Token);
        }
    }
}
