namespace OfficeIMO.Drawing;

internal sealed partial class OfficeAvifContainerReader {
    private void ReadPrimary(Box box) {
        int p = FullBox(box, 1, out uint flags);
        Require(flags == 0);
        var cursor = new Cursor(this, p, box.End);
        _primaryId = cursor.Id(_bytes[box.Start] == 1);
        Require(_primaryId != 0);
        cursor.End();
    }

    private void ReadItemTypes(Box box) {
        int p = FullBox(box, 1, out uint flags);
        Require(flags == 0);
        var cursor = new Cursor(this, p, box.End);
        int count = checked((int)cursor.Integer(_bytes[box.Start] == 0 ? 2 : 4));
        Require(count > 0 && count <= MaxItems);
        int found = 0;
        foreach (Box item in Boxes(cursor.Position, box.End)) {
            Require(item.Type == "infe" && ++found <= count);
            int itemStart = FullBox(item, 3, out uint itemFlags);
            Require(_bytes[item.Start] >= 2 && (itemFlags & ~1U) == 0);
            var entry = new Cursor(this, itemStart, item.End);
            uint id = entry.Id(_bytes[item.Start] == 3);
            Require(id != 0 && entry.Integer(2) == 0 && !_types.ContainsKey(id));
            string type = entry.Type();
            entry.SkipTerminatedString(); // Item name must terminate within its own box, without an unused allocation.
            if (type == "av01") entry.End();
            _types.Add(id, type);
        }
        Require(found == count);
    }

    /// <summary>Retains items stored whole in this file. Others are left out, so only a picture that needs one is refused.</summary>
    private void ReadLocations(Box box) {
        int p = FullBox(box, 2, out uint flags);
        Require(flags == 0);
        int version = _bytes[box.Start];
        var cursor = new Cursor(this, p, box.End);
        int sizes = (int)cursor.Integer(1);
        int sizes2 = (int)cursor.Integer(1);
        int offsetSize = sizes >> 4, lengthSize = sizes & 15;
        int baseSize = sizes2 >> 4, indexSize = sizes2 & 15;
        Require(IntegerSize(offsetSize) && IntegerSize(lengthSize) && IntegerSize(baseSize));
        Require(version == 0 ? indexSize == 0 : IntegerSize(indexSize));
        int count = checked((int)cursor.Integer(version == 2 ? 4 : 2));
        Require(count > 0 && count <= MaxItems);
        for (int i = 0; i < count; i++) {
            _options.CancellationToken.ThrowIfCancellationRequested();
            uint id = cursor.Id(version == 2);
            Require(id != 0 && !_locations.ContainsKey(id));
            int method = version == 0 ? 0 : (int)cursor.Integer(2) & 15; // 0 is the file and 1 the item data box.
            bool external = cursor.Integer(2) != 0;
            ulong baseOffset = cursor.Integer(baseSize);
            int extents = (int)cursor.Integer(2);
            Require(extents <= MaxItems); // Extents without fields take no bytes, so the file size does not bound them.
            ulong offset = 0, length = 0;
            for (int extent = 0; extent < extents; extent++) {
                if (version != 0) cursor.Integer(indexSize);
                offset = checked(baseOffset + cursor.Integer(offsetSize));
                length = cursor.Integer(lengthSize);
            }
            if (external || extents != 1 || length == 0) continue;
            if (method == 0) {
                foreach (Box data in _dataBoxes) if (TryLocate(id, data, 0, offset, length)) break;
            } else if (method == 1 && _itemData is Box items) {
                TryLocate(id, items, items.Start, offset, length);
            }
        }
        cursor.End();
    }

    private bool TryLocate(uint id, Box data, int origin, ulong offset, ulong length) {
        ulong end = (ulong)(data.End - origin);
        if (offset < (ulong)(data.Start - origin) || offset > end || length > end - offset) return false;
        _locations.Add(id, (origin + (int)offset, (int)length));
        return true;
    }

    private static bool IntegerSize(int size) => size is 0 or 4 or 8;

    private void ReadReferences(Box box) {
        int p = FullBox(box, 1, out uint flags);
        Require(flags == 0);
        bool large = _bytes[box.Start] == 1;
        foreach (Box reference in Boxes(p, box.End)) {
            var cursor = new Cursor(this, reference.Start, reference.End);
            uint from = cursor.Id(large);
            int count = (int)cursor.Integer(2);
            Require(from != 0 && count > 0 && count <= MaxItems);
            List<uint>? tiles = null;
            if (reference.Type == "dimg") {
                Require(!_derivations.ContainsKey(from));
                _derivations.Add(from, tiles = new List<uint>(count));
            }
            if (reference.Type == "prem") _premultipliedItems.Add(from);
            for (int i = 0; i < count; i++) {
                _options.CancellationToken.ThrowIfCancellationRequested();
                uint to = cursor.Id(large);
                Require(to != 0);
                tiles?.Add(to);
                if (reference.Type != "auxl") continue;
                if (!_auxiliaryItems.TryGetValue(to, out var auxiliaries)) _auxiliaryItems.Add(to, auxiliaries = new List<uint>());
                Require(++_auxiliaryCount <= MaxItems);
                auxiliaries.Add(from);
            }
            cursor.End();
        }
    }
}
