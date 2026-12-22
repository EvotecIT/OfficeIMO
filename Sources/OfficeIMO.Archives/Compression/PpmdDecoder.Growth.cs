namespace OfficeIMO.Archives.Compression;

internal sealed partial class PpmdDecoder {
    private readonly int[] _pending = new int[MaximumOrder + 2];

    private int FindEntry(int context, byte symbol) {
        Node[] nodes = _nodes;
        int last = nodes[context].Symbol;
        if (last == 0) return nodes[context + 1].Symbol == symbol ? context + 1 : throw Damaged();
        int entry = nodes[context + 1].Link;
        for (last += entry; nodes[entry].Symbol != symbol; entry++) if (entry == last) throw Damaged();
        return entry;
    }

    /// <summary>Counts the decoded symbol in the next shorter context as well, and returns its entry there.</summary>
    private int TeachShorter(byte symbol) {
        Node[] nodes = _nodes;
        int context = nodes[_current].Link, entry = FindEntry(context, symbol);
        if (nodes[context].Symbol != 0 && entry != nodes[context + 1].Link && nodes[entry].Count >= nodes[entry - 1].Count) {
            (nodes[entry - 1], nodes[entry]) = (nodes[entry], nodes[entry - 1]);
            entry--;
        }
        Raise(context, entry, 2);
        return entry;
    }

    private void Raise(int context, int entry, int amount) {
        ref Node node = ref _nodes[entry];
        if (_nodes[context].Symbol == 0) {
            if (node.Count < 32) node.Count++;
        } else if (node.Count < 115) {
            node.Count += (byte)amount;
            _nodes[context + 1].Total += (ushort)amount;
        }
    }

    private void GrowModelH(byte symbol) {
        Node[] nodes = _nodes;
        int hit = _hit, current = _current, count = nodes[hit].Count, link = nodes[hit].Link;
        if (count < 31 && nodes[current].Link != 0) TeachShorter(symbol);
        int next;
        if (_deficit == 0) {
            next = BuildContexts(current, hit, symbol, link, known: 0, includeHit: false);
            if (next == 0) {
                Restart();
                return;
            }
            nodes[hit].Link = _top = next;
            return;
        }
        if (!StoreText(symbol)) {
            Restart();
            return;
        }
        int fresh = -_textEnd;
        if (link == 0) {
            nodes[hit].Link = fresh;
            next = current;
        } else {
            next = link > 0 ? link : BuildContexts(current, hit, symbol, link, known: 0, includeHit: true);
            if (next == 0) {
                Restart();
                return;
            }
            if (--_deficit == 0) {
                fresh = next;
                if (_top != current) _textEnd--;
            }
        }
        if (_top != current && AddToLongerContexts(symbol, count, fresh) != 0) {
            Restart();
            return;
        }
        _top = next;
    }

    private void GrowModelI(byte symbol) {
        Node[] nodes = _nodes;
        int hit = _hit, current = _current, count = nodes[hit].Count, link = nodes[hit].Link;
        int known = count < 31 && nodes[current].Link != 0 ? TeachShorter(symbol) : 0;
        int next;
        if (_deficit == 0 && link != 0) {
            next = BuildContexts(current, hit, symbol, link, known, includeHit: false);
            nodes[hit].Link = next;
            if (next == 0) ReleaseMemory(_top);
            else _top = next;
            return;
        }
        if (!StoreText(symbol)) {
            ReleaseMemory(_top);
            return;
        }
        int fresh = -_textEnd;
        next = link == 0 ? LinkShorterContexts(symbol, fresh, known)
            : link < _unitsStart ? BuildContexts(current, hit, symbol, link, known, includeHit: true) : link;
        if (next == 0) {
            ReleaseMemory(_top);
            return;
        }
        if (--_deficit == 0) {
            fresh = next;
            if (_top != current) _textEnd--;
        }
        if (_top != current) {
            int refused = AddToLongerContexts(symbol, count, fresh);
            if (refused != 0) {
                ReleaseMemory(refused);
                return;
            }
        }
        _top = next;
    }

    /// <summary>Creates the one-symbol contexts that a text link stands for, one for every context on the shorter chain that
    /// carries the same link. Returns the longest one, or 0 when memory has run out.</summary>
    private int BuildContexts(int context, int hit, byte symbol, int textLink, int known, bool includeHit) {
        Node[] nodes = _nodes;
        if (textLink >= 0) throw Damaged();
        int pending = 0;
        if (includeHit) _pending[pending++] = hit;
        while (nodes[context].Link != 0) {
            context = nodes[context].Link;
            int entry = known;
            known = 0;
            if (entry == 0) {
                entry = FindEntry(context, symbol);
                if (_variantI) {
                    if (nodes[context].Symbol != 0) Raise(context, entry, 1);
                    else if (nodes[entry].Count < 24 && nodes[nodes[context].Link].Symbol == 0) nodes[entry].Count++;
                }
            }
            int link = nodes[entry].Link;
            if (link != textLink) {
                if (link <= 0) throw Damaged();
                context = link;
                break;
            }
            _pending[pending++] = entry;
        }
        if (pending == 0) return context;

        byte follower = ReadText(-textLink);
        int source = FindEntry(context, follower), count = nodes[source].Count;
        if (nodes[context].Symbol != 0) {
            int others = nodes[context + 1].Total - nodes[context].Symbol - count + (_variantI ? 1 : 0), seen = count - 1;
            if (others <= 0) throw Damaged();
            count = 5 * seen <= others ? 1
                : 2 * seen <= others ? 2
                : _variantI ? 1 + (seen + 2 * others - 3) / others : 2 + (2 * seen + others - 1) / (2 * others);
        }
        int flags = LiveRecord;
        if (_variantI) flags |= HighSuffixFlag * High(symbol) | HighSymbolFlag * High(follower);
        while (pending > 0) {
            int record = AllocateContext();
            if (record == 0) return 0;
            nodes[record] = new Node { Count = (byte)flags, Link = context };
            nodes[record + 1] = new Node { Symbol = follower, Count = (byte)count, Link = textLink - 1 };
            nodes[_pending[--pending]].Link = record;
            context = record;
        }
        return context;
    }

    /// <summary>Variant I: gives the fresh text link to every shorter context that has none for the symbol, down to the first
    /// one with a link. Returns the context to go on with, or 0 when memory has run out.</summary>
    private int LinkShorterContexts(byte symbol, int fresh, int known) {
        Node[] nodes = _nodes;
        nodes[_hit].Link = fresh;
        _deficit++;
        int context = _current, entry;
        while (true) {
            context = nodes[context].Link;
            if (context == 0) return RootContext;
            entry = known;
            known = 0;
            if (entry == 0) {
                entry = FindEntry(context, symbol);
                Raise(context, entry, 2);
            }
            if (nodes[entry].Link != 0) break;
            nodes[entry].Link = fresh;
            _deficit++;
        }
        int next = nodes[entry].Link;
        if (next < 0) nodes[entry].Link = next = BuildContexts(context, entry, symbol, next, known: 0, includeHit: true);
        if (_deficit == 1 && _current == _top) {
            nodes[_hit].Link = next;
            _textEnd--;
        }
        return next;
    }

    /// <summary>Adds the symbol to the contexts between the longest one and the one that knew it. Returns the first context
    /// that memory ran out for, or 0.</summary>
    private int AddToLongerContexts(byte symbol, int count, int link) {
        Node[] nodes = _nodes;
        int known = Symbols(_current), knownEscape = nodes[_current + 1].Total - known - count + 1;
        for (int context = _top; context != _current; context = nodes[context].Link) {
            ref Node header = ref nodes[context];
            ref Node body = ref nodes[context + 1];
            int symbols = header.Symbol + 1, total;
            if (symbols == 1) {
                int block = AllocateBlock(0);
                if (block == 0) return context;
                Node only = body;
                only.Count = (byte)(only.Count < 30 ? 2 * only.Count : 120);
                nodes[block] = only;
                body.Link = block;
                total = only.Count + _escapeSeed + (known > 3 ? 1 : 0);
            } else {
                if ((symbols & 1) == 0 && !MakeRoom(ref body, symbols / 2)) return context;
                total = body.Total;
                if (_variantI) total += 3 * symbols <= known ? 1 : 0;
                else total += (2 * symbols < known ? 1 : 0) + (4 * symbols <= known && total <= 8 * symbols ? 2 : 0);
            }
            uint weight = (uint)(2 * count * (total + 6)), scale = (uint)(knownEscape + total);
            int added, strict = _variantI ? 1 : 0;
            if (weight < 6 * scale) {
                added = 1 + (weight > scale ? 1 : 0) + (weight >= 4 * scale ? 1 : 0);
                total += 3 + strict;
            } else {
                added = 4 + (weight >= 9 * scale + strict ? 1 : 0) + (weight >= 12 * scale + strict ? 1 : 0) + (weight >= 15 * scale + strict ? 1 : 0);
                total += added;
            }
            nodes[body.Link + symbols] = new Node { Symbol = symbol, Count = (byte)added, Link = link };
            body.Total = (ushort)total;
            header.Symbol = (byte)symbols;
            if (_variantI) header.Count |= (byte)(HighSymbolFlag * High(symbol));
        }
        return 0;
    }

    /// <summary>Extends a full list of entries by one unit, moving it when that needs a larger block.</summary>
    private bool MakeRoom(ref Node body, int units) {
        int index = ClassOfUnits[units], larger = ClassOfUnits[units + 1];
        if (index == larger) return true;
        int moved = AllocateBlock(larger), block = body.Link;
        if (moved == 0) return false;
        Array.Copy(_nodes, block, _nodes, moved, units * NodesPerUnit);
        Push(block, index);
        body.Link = moved;
        return true;
    }
}
