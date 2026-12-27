using System.Security.Cryptography;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Compares an ISO media file (HEIC, AVIF, MP4) with the BMFF hash of its credential. The file is read as a stream.</summary>
internal sealed class C2paMediaBinding {
    private const int MaximumBoxes = 1_000_000;
    private const int MaximumBlocks = 1_000_000;
    private const int MaximumProofLength = 64 * 1024;
    private const long MaximumProofBytes = 64L * 1024 * 1024;
    private const int MaximumHoles = 1_000_000;
    private const int MaximumComparisons = 50_000_000;
    /// <summary>Length of a SHA-256 hash, the shortest that C2PA allows.</summary>
    private const int MinimumHashLength = 32;
    private const int BufferLength = 256 * 1024;
    /// <summary>The specification's exclusion entry leaves these first bytes of a media data box in the main hash.</summary>
    private const int MediaDataPrefix = 16;
    private const string Mismatch = "The content was changed after signing.", Malformed = "The content binding is not valid.";
    private readonly Stream _stream;
    private readonly C2paWorkBudget _budget;
    private readonly byte[] _buffer = new byte[BufferLength];
    private readonly Dictionary<long, List<OfficeIsoMediaBox>> _children = new();
    /// <summary>Excluded parts that can matter for the content, and those that only describe the file or fill space.</summary>
    private readonly SortedSet<string> _unprotected = new(StringComparer.Ordinal), _withoutContent = new(StringComparer.Ordinal);
    private int _boxes, _holes, _comparisons;

    internal C2paMediaBinding(Stream stream, C2paWorkBudget budget) {
        _stream = stream;
        _budget = budget;
    }

    internal void Validate(C2paAssertion assertion, string? claimAlgorithm, C2paFindings findings) {
        if (!assertion.Label.StartsWith("c2pa.hash.bmff.v2", StringComparison.Ordinal) && !assertion.Label.StartsWith("c2pa.hash.bmff.v3", StringComparison.Ordinal)) {
            findings.Unverified("assertion.bmffHash.unsupported", "The credential uses a content binding that the specification withdrew, so it cannot be relied on.");
            return;
        }
        try {
            Compare(assertion.Value, claimAlgorithm, findings);
        } catch (InvalidDataException) {
            findings.Unverified("assertion.bmffHash.unsupported", "The parts of this media file cannot be read, so its content was not checked.");
        }
    }

    /// <summary>Computes the hash of the whole file for a binding that is being written.</summary>
    internal byte[] Hash(object binding, string algorithm) {
        byte[] encoded = C2paCborWriter.Encode(binding);
        C2paCbor.TryDecode(encoded, 0, encoded.Length, out object? value);
        List<OfficeIsoMediaBox> root = ReadBoxes(0, _stream.Length);
        return HashBoxes(root, FindHoles(root, ReadExclusions(value)!), root.Count, algorithm, new C2paFindings())!;
    }

    private void Compare(object? value, string? claimAlgorithm, C2paFindings findings) {
        List<Exclusion>? exclusions = ReadExclusions(value);
        List<object?>? trees = C2paCbor.List(value, "merkle");
        byte[]? expected = C2paCbor.Bytes(value, "hash");
        if (exclusions == null || C2paCbor.Get(value, "merkle") != null && trees is not { Count: > 0 } || expected == null && trees == null) {
            findings.Failure("assertion.bmffHash.malformed", Malformed);
            return;
        }
        string? algorithm = C2paCbor.Text(value, "alg") ?? claimAlgorithm;
        List<OfficeIsoMediaBox> root = ReadBoxes(0, _stream.Length);
        List<List<Hole>> holes = FindHoles(root, exclusions);

        if (expected == null) {
            CompareStart(trees!, algorithm, root, holes, findings);
            return;
        }
        // A tree with a start hash describes separate fragments. Next to a hash of the whole file it has no defined meaning.
        if (trees?.Any(tree => C2paCbor.Get(tree, "initHash") != null) == true) {
            findings.Failure("assertion.bmffHash.malformed", Malformed);
            return;
        }
        byte[]? actual = HashBoxes(root, holes, root.Count, algorithm, findings);
        if (actual == null) return;
        if (!C2paStore.Same(actual, expected)) {
            findings.Failure("assertion.bmffHash.mismatch", Mismatch);
            return;
        }
        if (!CompareTrees(trees ?? new List<object?>(), algorithm, root, findings)) return;
        if (!CoversContent(root, holes, hasTrees: trees != null) || _unprotected.Count > 0 && HasUnprotectedData(root, holes)) {
            findings.Unverified("assertion.bmffHash.unsupported", "The binding does not cover all picture, sound or video data that the file can show, so the content cannot be confirmed.");
            return;
        }
        if (_unprotected.Count > 0) {
            findings.Information("assertion.bmffHash.additionalExclusionsPresent",
                "The signer left other parts of the file out of the binding. Those parts are not protected: " + string.Join(", ", _unprotected) + ".");
        }
        findings.Success("assertion.bmffHash.match", "The content is the one that was signed." + (_withoutContent.Count == 0 ? string.Empty :
            " Not protected, but not shown or played either: " + string.Join(", ", _withoutContent) + "."));
    }

    /// <summary>For a video in fragments, the start of the file has a hash of its own and each fragment is a leaf of a tree.</summary>
    private void CompareStart(List<object?> trees, string? algorithm, List<OfficeIsoMediaBox> root, List<List<Hole>> holes, C2paFindings findings) {
        int count = root.FindIndex(box => box.Type == "moof");
        if (count < 0) count = root.Count;
        foreach (object? tree in trees) {
            if (C2paCbor.Bytes(tree, "initHash") is not byte[] expected) {
                findings.Failure("assertion.bmffHash.malformed", Malformed);
                return;
            }
            byte[]? actual = HashBoxes(root, holes, count, C2paCbor.Text(tree, "alg") ?? algorithm, findings);
            if (actual == null) return;
            if (!C2paStore.Same(actual, expected)) {
                findings.Failure("assertion.bmffHash.mismatch", Mismatch);
                return;
            }
        }
        findings.Unverified("assertion.bmffHash.fragmented", "The video is signed in separate fragments. Its start matches, but this verifier does not check the fragments.");
    }

    private bool CompareTrees(List<object?> trees, string? algorithm, List<OfficeIsoMediaBox> root, C2paFindings findings) {
        bool Fail(string code, string message) {
            findings.Failure("assertion.bmffHash." + code, message);
            return false;
        }
        List<OfficeIsoMediaBox> media = root.Where(box => box.Type == "mdat").ToList();
        Dictionary<(long, long), List<(long Location, List<object?> Hashes)>>? proofs = ReadProofs(root);
        if (proofs == null) return Fail("malformed", Malformed);
        var seen = new HashSet<long>();
        foreach (object? tree in trees) {
            if (C2paCbor.Get(tree, "uniqueId") is not long uniqueId || C2paCbor.Get(tree, "localId") is not long localId ||
                C2paCbor.Get(tree, "count") is not long count || C2paCbor.List(tree, "hashes") is not List<object?> row ||
                localId < 0 || localId >= media.Count || !seen.Add(localId) || count < 0 || row.Count > count || row.Count == 0 && count > 0) return Fail("malformed", Malformed);
            string? treeAlgorithm = C2paCbor.Text(tree, "alg") ?? algorithm;
            if (C2paStore.Algorithm(treeAlgorithm) == null) return Fail("malformed", Malformed);
            proofs.TryGetValue((uniqueId, localId), out List<(long Location, List<object?> Hashes)>? own);
            proofs.Remove((uniqueId, localId));
            // Without extra boxes the credential itself holds the hash of every block.
            if (own == null ? row.Count != count : own.Count != count) return Fail("malformed", Malformed);

            OfficeIsoMediaBox box = media[(int)localId];
            // Producers start the first block where the exclusion entry starts. The specification's text says at the payload. The
            // main hash covers everything before the later of the two, so both leave no gap.
            bool matches = false;
            foreach (long start in new[] { Math.Min(box.Offset + MediaDataPrefix, box.EndOffset), box.DataOffset }.Distinct()) {
                List<long>? blocks = ReadBlocks(tree, box.EndOffset - start, count);
                if (blocks == null) continue;
                matches = true;
                long offset = start;
                for (int index = 0; index < blocks.Count && matches; index++) {
                    byte[] leaf = HashRange(offset, blocks[index], treeAlgorithm!);
                    offset += blocks[index];
                    matches = Proves(leaf, index, count, row, own == null ? null : own[index], treeAlgorithm!);
                }
                if (matches) break;
            }
            if (!matches) return Fail("mismatch", Mismatch);
        }
        if (proofs.Count > 0) return Fail("malformed", Malformed);
        // Every media data box needs a tree, because the main hash leaves its content out.
        if (trees.Count > 0 && media.Where((box, index) => box.EndOffset - box.Offset > MediaDataPrefix && !seen.Contains(index)).Any()) return Fail("malformed", Malformed);
        return true;
    }

    /// <summary>The block lengths a tree describes, or null when they do not fill the data exactly.</summary>
    private static List<long>? ReadBlocks(object? tree, long length, long count) {
        object? fixedSize = C2paCbor.Get(tree, "fixedBlockSize"), sizes = C2paCbor.Get(tree, "variableBlockSizes");
        if (count > MaximumBlocks) throw new C2paLimitException("The content binding divides the file into too many blocks.");
        var blocks = new List<long>();
        if (sizes != null) {
            if (fixedSize != null || sizes is not List<object?> list || list.Count != count) return null;
            foreach (object? item in list) {
                if (item is not long size || size < 0 || size > length) return null;
                blocks.Add(size);
                length -= size;
            }
            return length == 0 ? blocks : null;
        }
        long blockSize = fixedSize == null ? Math.Max(length, 1) : fixedSize as long? ?? 0;
        if (blockSize <= 0 || length / blockSize + (length % blockSize == 0 ? 0 : 1) != count) return null;
        for (long rest = length; rest > 0; rest -= blockSize) blocks.Add(Math.Min(rest, blockSize));
        return blocks;
    }

    /// <summary>
    /// Climbs from a leaf to the row of the tree that the credential holds. A node without a right neighbor moves up unchanged.
    /// </summary>
    private bool Proves(byte[] node, long index, long count, List<object?> row, (long Location, List<object?> Hashes)? proof, string algorithm) {
        if (proof != null && proof.Value.Location != index) return false;
        int used = 0;
        while (count > row.Count) {
            bool isRight = index % 2 == 1;
            if (isRight || index + 1 < count) {
                if (proof == null || used >= proof.Value.Hashes.Count || proof.Value.Hashes[used++] is not byte[] neighbor || neighbor.Length != node.Length) return false;
                var pair = new byte[node.Length * 2];
                Buffer.BlockCopy(isRight ? neighbor : node, 0, pair, 0, node.Length);
                Buffer.BlockCopy(isRight ? node : neighbor, 0, pair, node.Length, node.Length);
                node = C2paStore.Hash(pair, 0, pair.Length, algorithm, _budget)!;
            }
            index /= 2;
            count = (count + 1) / 2;
        }
        return count == row.Count && (proof == null || used == proof.Value.Hashes.Count) && C2paStore.Same(node, row[(int)index] as byte[]);
    }

    /// <summary>Reads the boxes that connect single blocks with the credential. Null when one is malformed or hides other data.</summary>
    private Dictionary<(long, long), List<(long Location, List<object?> Hashes)>>? ReadProofs(List<OfficeIsoMediaBox> root) {
        var proofs = new Dictionary<(long, long), List<(long, List<object?>)>>();
        var options = new OfficeProvenanceOptions { CancellationToken = _budget.CancellationToken };
        long total = 0;
        foreach (OfficeIsoMediaCredential credential in OfficeProvenanceIsoMedia.ReadCredentials(_stream, root, options, null, out _)) {
            if (!credential.IsAuxiliary) continue;
            long length = credential.Box.EndOffset - credential.ContentOffset;
            if (length > MaximumProofLength || (total += length) > MaximumProofBytes) throw new C2paLimitException("The hash boxes of this media file are larger than the verifier reads.");
            _budget.Hash(length);
            byte[] data = OfficeProvenanceIsoMedia.Read(_stream, credential.ContentOffset, (int)length, _budget.CancellationToken);
            // Padding is allowed behind the value. No hash covers it, so it must be empty.
            if (!C2paCbor.TryDecode(data, 0, data.Length, out object? proof, allowZeroPadding: true) ||
                proof is not Dictionary<object, object?> { Count: <= 4 } || C2paCbor.Get(proof, "uniqueId") is not long uniqueId ||
                C2paCbor.Get(proof, "localId") is not long localId || C2paCbor.Get(proof, "location") is not long location) return null;
            object? hashes = C2paCbor.Get(proof, "hashes");
            if (hashes is not (null or List<object?>)) return null;
            if (hashes is List<object?> list && list.Any(hash => hash is not byte[] { Length: >= MinimumHashLength })) return null;
            if (!proofs.TryGetValue((uniqueId, localId), out List<(long, List<object?>)>? own)) proofs.Add((uniqueId, localId), own = new());
            own.Add((location, hashes as List<object?> ?? new List<object?>()));
        }
        return proofs;
    }

    /// <summary>Whether the hashes cover the media data and the boxes that say how to play or show it.</summary>
    private bool CoversContent(List<OfficeIsoMediaBox> root, List<List<Hole>> holes, bool hasTrees) {
        bool complete = true;
        for (int index = 0; index < root.Count; index++) {
            if (holes[index].Count == 0) continue;
            OfficeIsoMediaBox box = root[index];
            bool whole = holes[index].Any(hole => hole.IsWholeBox && hole.Start == box.Offset);
            switch (box.Type) {
                case "mdat":
                    complete &= hasTrees && holes[index].All(hole => hole.Start >= box.Offset + MediaDataPrefix);
                    break;
                case "moov" or "moof" or "meta":
                    // Partial exclusions can change which samples or items a player selects.
                    complete = false;
                    foreach (Hole hole in holes[index]) _unprotected.Add(hole.Path);
                    break;
                case "ftyp" or "mfra" or "free" or "skip":
                    foreach (Hole hole in holes[index]) _withoutContent.Add(hole.Path);
                    break;
                default:
                    // The box of the credential itself has to be left out.
                    if (!whole || box.Type != "uuid" || !holes[index].Any(hole => hole.IsCredential)) _unprotected.Add(holes[index][0].Path);
                    break;
            }
        }
        return complete;
    }

    /// <summary>
    /// Whether a box that no hash covers holds data. When the tables that say where the content is are not covered either, they can
    /// be changed to point there.
    /// </summary>
    private bool HasUnprotectedData(List<OfficeIsoMediaBox> root, List<List<Hole>> holes) {
        for (int index = 0; index < root.Count; index++) {
            OfficeIsoMediaBox box = root[index];
            if (box.Type is not ("free" or "skip" or "uuid" or "ftyp" or "mfra") ||
                !holes[index].Any(hole => hole.IsWholeBox && hole.Start == box.Offset && !hole.IsCredential)) continue;
            // Only the file type is expected to have content, a short list of names.
            if (box.Type == "ftyp" && box.EndOffset - box.Offset <= 1024) continue;
            _stream.Position = box.DataOffset;
            for (long rest = box.EndOffset - box.DataOffset; rest > 0;) {
                int count = (int)Math.Min(rest, _buffer.Length);
                _budget.Hash(count);
                OfficeProvenanceBinary.ReadExactly(_stream, _buffer, 0, count);
                for (int position = 0; position < count; position++) if (_buffer[position] != 0) return true;
                rest -= count;
            }
        }
        return false;
    }

    /// <summary>Hashes the first boxes of the file, each after its position, without the excluded ranges.</summary>
    private byte[]? HashBoxes(List<OfficeIsoMediaBox> root, List<List<Hole>> holes, int count, string? algorithm, C2paFindings findings) {
        if (C2paStore.Algorithm(algorithm) is not HashAlgorithmName name) {
            findings.Failure("algorithm.unsupported", "The content binding uses a hash algorithm that C2PA does not allow.");
            return null;
        }
        using IncrementalHash hash = IncrementalHash.CreateHash(name);
        var position = new byte[8];
        for (int index = 0; index < count; index++) {
            OfficeIsoMediaBox box = root[index];
            // Boxes that are left out count too: a credential can ask for this hash many times.
            _budget.Hash(8L * (1 + holes[index].Count));
            if (holes[index].Any(hole => hole.IsWholeBox && hole.Start == box.Offset)) continue;
            OfficeProvenanceBinary.WriteUInt64(position, 0, (ulong)box.Offset, littleEndian: false);
            hash.AppendData(position);
            long start = box.Offset;
            foreach (Hole hole in holes[index].OrderBy(hole => hole.Start)) {
                if (hole.Start > start) Append(hash, start, hole.Start - start);
                start = Math.Max(start, hole.End);
            }
            Append(hash, start, box.EndOffset - start);
        }
        return hash.GetHashAndReset();
    }

    private byte[] HashRange(long offset, long length, string algorithm) {
        using IncrementalHash hash = IncrementalHash.CreateHash(C2paStore.Algorithm(algorithm)!.Value);
        Append(hash, offset, length);
        return hash.GetHashAndReset();
    }

    private void Append(IncrementalHash hash, long offset, long length) {
        if (length <= 0) return;
        _stream.Position = offset;
        while (length > 0) {
            int count = (int)Math.Min(length, _buffer.Length);
            _budget.Hash(count);
            OfficeProvenanceBinary.ReadExactly(_stream, _buffer, 0, count);
            hash.AppendData(_buffer, 0, count);
            length -= count;
        }
    }

    private List<OfficeIsoMediaBox> ReadBoxes(long start, long end) {
        _budget.Hash(0);
        List<OfficeIsoMediaBox> boxes = OfficeProvenanceIsoMedia.ReadBoxes(_stream, start, end, MaximumBoxes - _boxes, _budget.CancellationToken);
        _boxes += boxes.Count;
        return boxes;
    }

    private List<OfficeIsoMediaBox> Children(OfficeIsoMediaBox box) {
        if (_children.TryGetValue(box.Offset, out List<OfficeIsoMediaBox>? children)) return children;
        return _children[box.Offset] = ReadBoxes(OfficeProvenanceIsoMedia.GetChildOffset(_stream, box, _budget.CancellationToken), box.EndOffset);
    }

    private List<List<Hole>> FindHoles(List<OfficeIsoMediaBox> root, List<Exclusion> exclusions) {
        var holes = new List<List<Hole>>(root.Count);
        var positions = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (OfficeIsoMediaBox box in root) {
            var own = new List<Hole>();
            int position = positions[box.Type] = positions.TryGetValue(box.Type, out int count) ? count + 1 : 1;
            foreach (Exclusion exclusion in exclusions) {
                CountComparison();
                Match(exclusion, box, position, depth: 0, own);
            }
            holes.Add(own);
        }
        return holes;
    }

    /// <summary>Bounds the product of exclusions, their conditions and the boxes of the file.</summary>
    private void CountComparison() {
        _budget.CancellationToken.ThrowIfCancellationRequested();
        if (++_comparisons > MaximumComparisons) throw new C2paLimitException("The content binding leaves out too many parts of the file.");
    }

    private void AddHole(List<Hole> holes, Hole hole) {
        if (++_holes > MaximumHoles) throw new C2paLimitException("The content binding leaves out too many parts of the file.");
        holes.Add(hole);
    }

    private void Match(Exclusion exclusion, OfficeIsoMediaBox box, int position, int depth, List<Hole> holes) {
        (string type, int index) = exclusion.Nodes[depth];
        if (type != box.Type || index != 0 && index != position) return;
        if (depth < exclusion.Nodes.Count - 1) {
            var positions = 0;
            foreach (OfficeIsoMediaBox child in Children(box)) {
                CountComparison();
                if (child.Type == exclusion.Nodes[depth + 1].Type) Match(exclusion, child, ++positions, depth + 1, holes);
            }
            return;
        }
        long size = box.EndOffset - box.Offset;
        if (exclusion.Length is long length && length != size) return;
        if (exclusion.Version != null || exclusion.Flags != null) {
            if (box.EndOffset - box.DataOffset < 4) return;
            byte[] header = OfficeProvenanceIsoMedia.Read(_stream, box.DataOffset, 4, _budget.CancellationToken);
            if (exclusion.Version is long version && version != header[0]) return;
            if (exclusion.Flags is byte[] flags) {
                for (int bit = 0; bit < 3; bit++) if ((exclusion.ExactFlags ? header[bit + 1] : header[bit + 1] & flags[bit]) != flags[bit]) return;
            }
        }
        foreach ((long offset, byte[] value) in exclusion.Data) {
            CountComparison();
            if (offset > size - value.Length) return;
            _budget.Hash(value.Length);
            if (!C2paStore.Same(OfficeProvenanceIsoMedia.Read(_stream, box.Offset + offset, value.Length, _budget.CancellationToken), value)) return;
        }
        if (exclusion.Ranges == null) {
            AddHole(holes, new Hole(box.Offset, box.EndOffset, exclusion.Path, true, OfficeProvenanceIsoMedia.IsCredential(_stream, box, _budget.CancellationToken)));
            return;
        }
        foreach ((long offset, long count) in exclusion.Ranges) {
            if (offset >= size) break; // The ranges are in order.
            AddHole(holes, new Hole(box.Offset + offset, count == 0 || count > size - offset ? box.EndOffset : box.Offset + offset + count, exclusion.Path, false, false));
        }
    }

    /// <summary>Reads the list of excluded boxes. Null when it is missing or malformed.</summary>
    private static List<Exclusion>? ReadExclusions(object? value) {
        if (C2paCbor.List(value, "exclusions") is not { Count: > 0 } items) return null;
        if (items.Count > 1000) throw new C2paLimitException("The content binding contains too many exclusions.");
        var exclusions = new List<Exclusion>();
        foreach (object? item in items) {
            if (C2paCbor.Text(item, "xpath") is not string path || path.Length < 5 || path[0] != '/') return null;
            var nodes = new List<(string, int)>();
            foreach (string node in path.Substring(1).Split('/')) {
                int index = 0;
                if (node.Length != 4) {
                    if (node.Length is < 7 or > 15 || node[4] != '[' || node[node.Length - 1] != ']' || node[5] == '0') return null;
                    for (int digit = 5; digit < node.Length - 1; digit++) {
                        if (node[digit] is < '0' or > '9') return null;
                        index = index * 10 + node[digit] - '0';
                    }
                }
                nodes.Add((node.Substring(0, 4), index));
            }
            if (nodes.Count > 32) return null;
            object? length = C2paCbor.Get(item, "length"), version = C2paCbor.Get(item, "version"), flags = C2paCbor.Get(item, "flags"),
                data = C2paCbor.Get(item, "data"), subset = C2paCbor.Get(item, "subset"), exact = C2paCbor.Get(item, "exact");
            if (length is not (null or long) || version is not (null or long) || flags is not (null or byte[] { Length: 3 }) ||
                data is not (null or List<object?>) || subset is not (null or List<object?> { Count: > 0 }) || exact is not (null or bool)) return null;
            var conditions = new List<(long, byte[])>();
            foreach (object? condition in data as List<object?> ?? new List<object?>()) {
                if (C2paCbor.Get(condition, "offset") is not long offset || offset < 0 || C2paCbor.Bytes(condition, "value") is not byte[] bytes) return null;
                conditions.Add((offset, bytes));
            }
            List<(long, long)>? ranges = null;
            if (subset is List<object?> parts) {
                ranges = new List<(long, long)>();
                long previousEnd = 0;
                foreach (object? part in parts) {
                    if (C2paCbor.Get(part, "offset") is not long offset || C2paCbor.Get(part, "length") is not long count ||
                        offset < previousEnd || count < 0 || count > long.MaxValue - offset || count == 0 && ranges.Count != parts.Count - 1) return null;
                    ranges.Add((offset, count));
                    previousEnd = offset + count;
                }
            }
            exclusions.Add(new Exclusion(path, nodes, length as long?, version as long?, flags as byte[], exact is not false, conditions, ranges));
        }
        return exclusions;
    }

    private sealed record Exclusion(string Path, List<(string Type, int Index)> Nodes, long? Length, long? Version, byte[]? Flags, bool ExactFlags,
        List<(long Offset, byte[] Value)> Data, List<(long Offset, long Length)>? Ranges);

    private readonly record struct Hole(long Start, long End, string Path, bool IsWholeBox, bool IsCredential);
}
