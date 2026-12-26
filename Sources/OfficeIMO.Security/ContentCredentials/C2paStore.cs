using System.Security.Cryptography;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>One JUMBF superbox: its identity, its byte range and the boxes inside it.</summary>
internal sealed class C2paBox {
    private Dictionary<string, C2paBox?>? _byLabel;

    internal C2paBox(string uuid, string label, int contentOffset, int end) {
        Uuid = uuid;
        Label = label;
        ContentOffset = contentOffset;
        End = end;
    }

    /// <summary>The first four characters of the type UUID, for example <c>c2cl</c>; empty for other UUIDs.</summary>
    internal string Uuid { get; }
    internal string Label { get; }
    /// <summary>Offset of the description box: the hash of a superbox starts behind the superbox header.</summary>
    internal int ContentOffset { get; }
    internal int End { get; }
    internal List<C2paBox> Children { get; } = new();
    internal List<(string Type, int Offset, int Length)> Contents { get; } = new();

    /// <summary>Finds a box by label once the store is read. Two boxes with one label make every reference to it ambiguous, so neither is found.</summary>
    internal C2paBox? Child(string label) {
        if (_byLabel == null) {
            _byLabel = new Dictionary<string, C2paBox?>(StringComparer.Ordinal);
            foreach (C2paBox child in Children) _byLabel[child.Label] = _byLabel.ContainsKey(child.Label) ? null : child;
        }
        return _byLabel.TryGetValue(label, out C2paBox? found) ? found : null;
    }
}

/// <summary>A parsed C2PA manifest store with URI resolution and box hashing.</summary>
internal sealed class C2paStore {
    private const int MaximumDepth = 8;
    private const int MaximumBoxes = 65_536;
    private const string UriPrefix = "self#jumbf=";
    private static readonly byte[] C2paUuidTail = { 0x00, 0x11, 0x00, 0x10, 0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71 };
    private readonly C2paWorkBudget _budget;
    private int _boxes;

    private C2paStore(byte[] data, C2paWorkBudget budget) {
        Data = data;
        _budget = budget;
        Root = null!;
    }

    internal byte[] Data { get; }
    internal C2paBox Root { get; private set; }

    internal static C2paStore? TryRead(byte[] data, C2paWorkBudget budget) {
        var store = new C2paStore(data, budget);
        C2paBox? root = store.ReadSuperbox(0, data.Length, 0);
        if (root == null || root.Uuid != "c2pa" || root.Label != "c2pa" || root.Contents.Count != 0) return null;
        store.Root = root;
        return store;
    }

    private C2paBox? ReadSuperbox(int offset, int available, int depth) {
        if (depth > MaximumDepth) throw new C2paLimitException("The manifest store is nested too deeply.");
        if (!OfficeC2paManifestStore.TryOpenSuperbox(Data, offset, available, out byte[] uuid, out string label, out int cursor, out int end) ||
            !OfficeC2paManifestStore.TryReadBox(Data, offset, available, out int headerLength, out _, out _)) return null;
        var box = new C2paBox(ShortUuid(uuid), label, offset + headerLength, end);
        while (cursor < end) {
            if (++_boxes > MaximumBoxes) throw new C2paLimitException("The manifest store contains too many boxes.");
            if (!OfficeC2paManifestStore.TryReadBox(Data, cursor, end - cursor, out int header, out ulong length, out string type)) return null;
            if (type == "jumb") {
                C2paBox? child = ReadSuperbox(cursor, (int)length, depth + 1);
                if (child == null) return null;
                box.Children.Add(child);
            } else {
                box.Contents.Add((type, cursor + header, (int)length - header));
            }
            cursor += (int)length;
        }
        return box;
    }

    private static string ShortUuid(byte[] uuid) {
        for (int index = 0; index < C2paUuidTail.Length; index++) if (uuid[index + 4] != C2paUuidTail[index]) return string.Empty;
        return System.Text.Encoding.ASCII.GetString(uuid, 0, 4);
    }

    /// <summary>Turns a JUMBF URI into its path from the store. Returns null for anything that is not a plain path into this store.</summary>
    internal static string[]? SplitUri(string? uri, string manifestLabel) {
        if (uri == null || !uri.StartsWith(UriPrefix, StringComparison.Ordinal)) return null;
        string path = uri.Substring(UriPrefix.Length);
        string[] parts;
        if (path.Length > 0 && path[0] == '/') {
            parts = path.Substring(1).Split('/');
            if (parts.Length < 2 || parts[0] != "c2pa") return null;
            parts = parts.Skip(1).ToArray();
        } else {
            parts = path.Split('/');
            // Early producers left out the first slash of a full path. No box inside a manifest is called "c2pa".
            parts = parts[0] == "c2pa" ? parts.Skip(1).ToArray() : new[] { manifestLabel }.Concat(parts).ToArray();
        }
        return parts.Length == 0 || parts.Any(part => part.Length == 0 || part == "." || part == "..") ? null : parts;
    }

    internal C2paBox? Resolve(string[]? path) {
        if (path == null) return null;
        C2paBox? box = Root;
        foreach (string part in path) {
            box = box.Child(part);
            if (box == null) return null;
        }
        return box;
    }

    /// <summary>Hashes a superbox the way hashed URIs do: everything except the superbox header.</summary>
    internal byte[]? Hash(C2paBox box, string? algorithm) =>
        Hash(Data, box.ContentOffset, box.End - box.ContentOffset, algorithm, _budget);

    internal static byte[]? Hash(byte[] data, int offset, int length, string? algorithm, C2paWorkBudget budget) {
        HashAlgorithmName? name = Algorithm(algorithm);
        if (name == null) return null;
        budget.Hash(length);
        using IncrementalHash hash = IncrementalHash.CreateHash(name.Value);
        hash.AppendData(data, offset, length);
        return hash.GetHashAndReset();
    }

    /// <summary>The absolute URI of a box in the store.</summary>
    internal static string CreateUri(params string[] path) => UriPrefix + "/c2pa/" + string.Join("/", path);

    internal static HashAlgorithmName? Algorithm(string? name) => name switch {
        "sha256" => HashAlgorithmName.SHA256,
        "sha384" => HashAlgorithmName.SHA384,
        "sha512" => HashAlgorithmName.SHA512,
        _ => null
    };

    internal static bool Same(byte[]? left, byte[]? right) =>
        left != null && right != null && Org.BouncyCastle.Utilities.Arrays.FixedTimeEquals(left, right);

    /// <summary>Decodes a box that must hold exactly one CBOR content box.</summary>
    internal object? DecodeCbor(C2paBox box) {
        if (box.Children.Count != 0 || box.Contents.Count != 1 || box.Contents[0].Type != "cbor") return null;
        _budget.Hash(box.Contents[0].Length); // Decoding counts as work too, and stops when the time is up.
        return C2paCbor.TryDecode(Data, box.Contents[0].Offset, box.Contents[0].Length, out object? value) ? value : null;
    }

    internal byte[] CopyContent(C2paBox box) =>
        OfficeC2paStoreLocation.Copy(Data, box.Contents[0].Offset, box.Contents[0].Length);

    internal bool IsZeroed(C2paBox box) {
        foreach ((_, int offset, int length) in box.Contents) {
            for (int index = 0; index < length; index++) if (Data[offset + index] != 0) return false;
        }
        return box.Children.All(IsZeroed);
    }
}

/// <summary>Reads fields of decoded CBOR maps without trusting their types.</summary>
internal static class C2paCbor {
    private const int DefaultItems = 50_000;

    /// <summary>Decodes CBOR. Malformed data returns false, while data over a limit ends the check without a verdict.</summary>
    internal static bool TryDecode(byte[] data, int offset, int length, out object? value, int maximumItems = DefaultItems, bool allowZeroPadding = false) {
        try {
            return OfficeCborReader.TryDecode(data, offset, length, out value,
                new OfficeCborMapComparisonBudget((int)Math.Min(OfficeCborMapComparisonBudget.DefaultLimit, maximumItems * 8L)), maximumItems, throwOnLimit: true, allowZeroPadding);
        } catch (OfficeCborLimitException) {
            throw new C2paLimitException("A part of the credential holds more data than the verifier reads.");
        }
    }

    internal static object? Get(object? map, object key) =>
        map is Dictionary<object, object?> values && values.TryGetValue(key, out object? value) ? value : null;

    internal static bool Has(object? map, object key) => map is Dictionary<object, object?> values && values.ContainsKey(key);
    internal static string? Text(object? map, string key) => Get(map, key) as string;
    internal static byte[]? Bytes(object? map, string key) => Get(map, key) as byte[];
    internal static List<object?>? List(object? map, object key) => Get(map, key) as List<object?>;
}
