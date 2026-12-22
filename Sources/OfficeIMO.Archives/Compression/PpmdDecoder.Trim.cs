namespace OfficeIMO.Archives.Compression;

/// <summary>Variant I when the arena is full: take back the unfinished update, then restart or drop the least useful contexts.</summary>
internal sealed partial class PpmdDecoder {
    private const byte DroppedClass = byte.MaxValue;
    private const int CompactedBytes = 16384;
    private const int KeptEmptyOrder = 9;

    private int RootContext => _nodes.Length - NodesPerUnit;

    private long UsedMemory {
        get {
            long used = _arenaSize - (long)(_gapHigh - _gapLow) * NodeSize - (_textLimit - _textEnd);
            for (int i = 0; i < _free.Length; i++) used -= (long)_freeCount[i] * ClassUnits[i] * UnitSize;
            return used;
        }
    }

    /// <param name="refused">The first context on the shorter chain that has not received the decoded symbol.</param>
    private void ReleaseMemory(int refused) {
        Node[] nodes = _nodes;
        _textEnd = 0;
        int context = _top;
        for (; context != refused; context = nodes[context].Link) {
            int symbols = nodes[context].Symbol--;
            if (symbols == 1) {
                int block = nodes[context + 1].Link;
                BecomeSingle(context, block);
                ReleaseUnit(block);
            } else {
                Tighten(context, UnitsFor(symbols + 1), halve: 0);
            }
        }
        for (; context != _current; context = nodes[context].Link) {
            ref Node body = ref nodes[context + 1];
            int symbols = Symbols(context);
            if (symbols == 1) body.Count = (byte)((body.Count + 1) >> 1);
            else if ((body.Total += 4) > 128 + 4 * (symbols - 1)) Tighten(context, UnitsFor(symbols), halve: 1);
        }
        if (!_trimsWhenFull || UsedMemory < _arenaSize / 2) {
            Restart();
            return;
        }
        do {
            _token.ThrowIfCancellationRequested();
            _budget.Charge(0, UsedMemory);
            Trim(RootContext, 0);
            RaiseUnitsStart();
        } while (UsedMemory > 3 * (_arenaSize / 4));
        _mergeWait = 0;
        _deficit = _order;
        _top = RootContext;
    }

    private void ReleaseUnit(int unit) {
        if (unit == _unitsStart) MoveUnitsStart(1);
        else Push(unit, 0);
    }

    /// <summary>Moves the last remaining entry of a list into its context record.</summary>
    private void BecomeSingle(int context, int entryPosition) {
        Node entry = _nodes[entryPosition];
        entry.Count = (byte)((entry.Count + 11) >> 3);
        _nodes[context + 1] = entry;
        ref Node header = ref _nodes[context];
        header.Count = (byte)(LiveRecord | header.Count & HighSuffixFlag | HighSymbolFlag * High(entry.Symbol));
    }

    /// <summary>Fits the block and total of a context to the entries it has left.</summary>
    private void Tighten(int context, int units, int halve) {
        Node[] nodes = _nodes;
        ref Node header = ref nodes[context];
        ref Node body = ref nodes[context + 1];
        int symbols = header.Symbol + 1, kept = UnitsFor(symbols);
        if (kept != units) body.Link = Shrink(body.Link, units, kept);
        int total = body.Total, escape = total, sum = 0, high = 0;
        if (total >= 32768) halve = 1;
        for (int i = body.Link, end = i + symbols; i < end; i++) {
            ref Node entry = ref nodes[i];
            escape -= entry.Count;
            entry.Count = (byte)((entry.Count + halve) >> halve);
            sum += entry.Count;
            high |= High(entry.Symbol);
        }
        body.Total = (ushort)(sum + ((escape + halve) >> halve));
        header.Count = (byte)(LiveRecord | header.Count & (HighSuffixFlag | RescaledFlag * halve) | HighSymbolFlag * high);
    }

    /// <summary>Drops what lies under a context without a deeper record. Returns the context, or 0 when it is gone too.</summary>
    private int Trim(int context, int order) {
        Node[] nodes = _nodes;
        ref Node header = ref nodes[context];
        ref Node body = ref nodes[context + 1];
        int symbols = header.Symbol + 1;
        if (symbols == 1) {
            if (body.Link >= _unitsStart) {
                body.Link = order < _order ? Trim(body.Link, order + 1) : 0;
                if (body.Link != 0 || order <= KeptEmptyOrder) return context;
            }
            ReleaseUnit(context);
            return 0;
        }

        int units = UnitsFor(symbols), index = ClassOfUnits[units], block = body.Link;
        if ((block - _unitsStart) * NodeSize <= CompactedBytes && _free[index] != 0 && block <= _free[index]) {
            int moved = Pop(index);
            Array.Copy(nodes, block, nodes, moved, units * NodesPerUnit);
            if (block == _unitsStart) MoveUnitsStart(ClassUnits[index]);
            else Push(block, index);
            body.Link = block = moved;
        }
        int left = symbols;
        for (int i = block + symbols - 1; i >= block; i--) {
            ref Node entry = ref nodes[i];
            if (entry.Link >= _unitsStart) {
                entry.Link = order < _order ? Trim(entry.Link, order + 1) : 0;
                continue;
            }
            Node dead = entry;
            dead.Link = 0;
            entry = nodes[block + --left];
            // The root keeps all of its symbols, in a new order.
            if (order == 0) nodes[block + left] = dead;
        }
        if (left == symbols || order == 0) return context;
        if (left <= 1) {
            if (left == 1) {
                header.Symbol = 0;
                BecomeSingle(context, block);
            }
            Push(block, index);
            if (left == 1) return context;
            ReleaseUnit(context);
            return 0;
        }
        header.Symbol = (byte)(left - 1);
        Tighten(context, units, body.Total > 16 * (left - 1) ? 1 : 0);
        return context;
    }

    /// <summary>Gives free blocks at the start of the units back to the text area.</summary>
    private void RaiseUnitsStart() {
        Node[] nodes = _nodes;
        bool dropped = false;
        while (_unitsStart < nodes.Length && (_unitsStart != _gapLow || _gapLow == _gapHigh) && nodes[_unitsStart].Count == FreeMark) {
            ref Node block = ref nodes[_unitsStart];
            int units = ClassUnits[block.Symbol];
            _freeCount[block.Symbol]--;
            block.Symbol = DroppedClass;
            MoveUnitsStart(units);
            dropped = true;
        }
        if (!dropped) return;
        for (int index = 0; index < ClassCount; index++) {
            int previous = 0;
            for (int block = _free[index]; block != 0; block = nodes[block].Link) {
                if (nodes[block].Symbol == DroppedClass) continue;
                if (previous == 0) _free[index] = block;
                else nodes[previous].Link = block;
                previous = block;
            }
            if (previous == 0) _free[index] = 0;
            else nodes[previous].Link = 0;
        }
    }
}
