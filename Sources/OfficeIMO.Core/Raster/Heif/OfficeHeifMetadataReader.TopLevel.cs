namespace OfficeIMO.Drawing;

/// <summary>One top-level box of an AVIF or HEIF file, with offsets from the start of the file.</summary>
internal readonly struct OfficeHeifFileBox {
    internal OfficeHeifFileBox(string type, int offset, int dataOffset, int endOffset) {
        Type = type;
        Offset = offset;
        DataOffset = dataOffset;
        EndOffset = endOffset;
    }

    internal string Type { get; }
    internal int Offset { get; }
    internal int DataOffset { get; }
    internal int EndOffset { get; }
}

public static partial class OfficeHeifMetadataReader {
    /// <summary>Lists the top-level boxes. Fails when the boxes do not cover the file exactly.</summary>
    internal static bool TryReadTopLevelBoxes(byte[] data, out IReadOnlyList<OfficeHeifFileBox> boxes, CancellationToken cancellationToken) {
        var found = new List<OfficeHeifFileBox>();
        bool success = TryRun(data, cancellationToken, parser => parser.TryReadTopLevelBoxes(data, found));
        boxes = found;
        return success;
    }

    /// <summary>Finds the <c>idat</c> box, which stores item data inside the metadata.</summary>
    internal static OfficeHeifFileBox? FindItemDataBox(byte[] data, CancellationToken cancellationToken) {
        OfficeHeifFileBox? found = null;
        return TryRun(data, cancellationToken, parser => parser.TryFindItemDataBox(data, out found)) ? found : null;
    }

    private sealed partial class Parser {
        internal bool TryReadTopLevelBoxes(byte[] data, List<OfficeHeifFileBox> boxes) {
            foreach (Box box in EnumerateBoxes(data, 0, data.Length)) {
                boxes.Add(new OfficeHeifFileBox(box.Type, box.Offset, box.DataOffset, box.EndOffset));
            }
            return boxes.Count > 0;
        }

        internal bool TryFindItemDataBox(byte[] data, out OfficeHeifFileBox? itemData) {
            itemData = null;
            if (!TryFindMetaBox(data, out Box meta) || meta.DataOffset + 4 > meta.EndOffset) return false;
            foreach (Box box in EnumerateBoxes(data, meta.DataOffset + 4, meta.EndOffset)) {
                if (box.Type == "idat") itemData = new OfficeHeifFileBox(box.Type, box.Offset, box.DataOffset, box.EndOffset);
            }
            return itemData != null;
        }
    }
}
