using System.Security.Cryptography;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Compares a file with the content binding of its credential.</summary>
internal sealed class C2paContentBinding {
    private const int MaximumRanges = 65_536;
    private readonly byte[] _asset;
    private readonly OfficeProvenanceAssetFormat _format;
    private readonly int _storeOffset;
    private readonly int _storeLength;
    private readonly C2paWorkBudget _budget;
    private readonly Stream? _media;

    /// <param name="asset">The complete file. Empty for audio and video, which is only read as a stream.</param>
    /// <param name="format">Its container format.</param>
    /// <param name="storeOffset">First byte of the carrier that holds the credential.</param>
    /// <param name="storeLength">Length of that carrier.</param>
    /// <param name="budget">Work limits.</param>
    /// <param name="media">The file as a stream when it is an ISO media file.</param>
    internal C2paContentBinding(byte[] asset, OfficeProvenanceAssetFormat format, int storeOffset, int storeLength, C2paWorkBudget budget, Stream? media) {
        _asset = asset;
        _format = format;
        _storeOffset = storeOffset;
        _storeLength = storeLength;
        _budget = budget;
        _media = media;
    }

    internal void Validate(C2paAssertion assertion, string? claimAlgorithm, bool followedUpdate, bool hasPartHashes, C2paFindings findings) {
        var result = new C2paFindings();
        switch (assertion.Kind) {
            case "c2pa.hash.data": ValidateData(assertion.Value, claimAlgorithm, followedUpdate, result); break;
            case "c2pa.hash.boxes": ValidateBoxes(assertion.Value, claimAlgorithm, result); break;
            case "c2pa.hash.collection.data": ValidateCollection(assertion.Value, claimAlgorithm, result); break;
            default:
                if (_media != null) new C2paMediaBinding(_media, _budget).Validate(assertion, claimAlgorithm, result);
                else result.Failure("assertion.bmffHash.mismatch", "The credential belongs to a HEIC, AVIF or MP4 file, and this is another format.");
                break;
        }
        // A file can also be described part by part. That alternative is not implemented, so a mismatch is then not final.
        bool undecided = hasPartHashes && result.Items.Any(item => item.Kind == C2paFindingKind.Failure && item.Code.EndsWith(".mismatch", StringComparison.Ordinal));
        foreach (C2paFinding finding in result.Items) {
            findings.Add(undecided && finding.Kind == C2paFindingKind.Failure
                ? new C2paFinding(C2paFindingKind.Unverified, "assertion.multiAssetHash.unsupported", "The file is bound part by part, which this verifier does not check.")
                : finding);
        }
    }

    private static HashAlgorithmName? ReadAlgorithm(string? name, C2paFindings findings) {
        HashAlgorithmName? algorithm = C2paStore.Algorithm(name);
        if (algorithm == null) findings.Failure("algorithm.unsupported", "The content binding uses a hash algorithm that C2PA does not allow.");
        return algorithm;
    }

    /// <summary>Reads sorted, non-overlapping byte ranges. Returns null when they are malformed.</summary>
    private static List<(long Start, long Length)>? ReadRanges(IReadOnlyList<object?> values) {
        if (values.Count > MaximumRanges) throw new C2paLimitException("The content binding contains too many ranges.");
        var ranges = new List<(long Start, long Length)>();
        long previousEnd = 0;
        foreach (object? value in values) {
            if (C2paCbor.Get(value, "start") is not long start || C2paCbor.Get(value, "length") is not long length ||
                start < previousEnd || length < 0 || start > long.MaxValue - length) return null;
            ranges.Add((start, length));
            previousEnd = start + length;
        }
        return ranges;
    }

    private void Append(IncrementalHash hash, long offset, long length) {
        if (length <= 0) return;
        _budget.Hash(length);
        hash.AppendData(_asset, (int)offset, (int)length);
    }

    /// <summary>Hashes a range of the file with holes. The holes must lie inside the range.</summary>
    private void AppendExcept(IncrementalHash hash, long start, long end, IEnumerable<(long Start, long Length)> holes) {
        foreach ((long holeStart, long holeLength) in holes) {
            Append(hash, start, holeStart - start);
            start = holeStart + holeLength;
        }
        Append(hash, start, end - start);
    }

    private void ValidateData(object? value, string? claimAlgorithm, bool followedUpdate, C2paFindings findings) {
        HashAlgorithmName? algorithm = ReadAlgorithm(C2paCbor.Text(value, "alg") ?? claimAlgorithm, findings);
        if (algorithm == null) return;
        object? exclusions = C2paCbor.Get(value, "exclusions");
        List<(long Start, long Length)>? ranges = exclusions is null or List<object?> ? ReadRanges(exclusions as List<object?> ?? new List<object?>()) : null;
        if (ranges == null) {
            findings.Failure("assertion.dataHash.malformed", "The content binding is not valid.");
            return;
        }
        if (followedUpdate) ranges = MoveForUpdate(ranges);
        if (_storeLength == 0 || _asset.Length == 0) {
            findings.Unverified("assertion.dataHash.unsupported", "This verifier cannot tell which bytes of this file hold the credential.");
            return;
        }

        bool coversStore = false, coversOther = false;
        foreach ((long start, long length) in ranges) {
            long end = start + length;
            if (end > _asset.Length) {
                findings.Failure("assertion.dataHash.mismatch", "The content was changed after signing.");
                return;
            }
            if (length == 0) continue;
            bool touches = start < (long)_storeOffset + _storeLength && end > _storeOffset;
            if (!touches) {
                coversOther |= !IsTiffCount(start, length);
                continue;
            }
            // Whatever else hides in the range that skips the credential could be changed without anyone noticing.
            if (start < _storeOffset || end > (long)_storeOffset + _storeLength) {
                findings.Failure("assertion.dataHash.mismatch", "The content binding leaves out more than the credential itself.");
                return;
            }
            coversStore = true;
        }
        using IncrementalHash hash = IncrementalHash.CreateHash(algorithm.Value);
        AppendExcept(hash, 0, _asset.Length, ranges);
        if (!coversStore || !C2paStore.Same(hash.GetHashAndReset(), C2paCbor.Bytes(value, "hash"))) {
            findings.Failure("assertion.dataHash.mismatch", "The content was changed after signing.");
            return;
        }
        if (coversOther) {
            findings.Information("assertion.dataHash.additionalExclusionsPresent", "The signer left other parts of the file, such as metadata, out of the binding. Those parts are not protected.");
        }
        findings.Success("assertion.dataHash.match", "The content is the one that was signed.");
    }

    /// <summary>
    /// In a TIFF file the count field of the credential's directory entry changes with the credential, so the
    /// specification leaves it out of the binding as well.
    /// </summary>
    private bool IsTiffCount(long start, long length) {
        if (_format != OfficeProvenanceAssetFormat.Tiff || length is not (4 or 8) || start < 12) return false;
        return OfficeProvenanceBinary.ReadUInt16(_asset, (int)start - 4, littleEndian: _asset[0] == (byte)'I') == OfficeProvenanceTiff.C2paTag;
    }

    /// <summary>An update manifest makes the store longer: the store's range grows and everything behind it moves.</summary>
    private List<(long Start, long Length)> MoveForUpdate(List<(long Start, long Length)> ranges) {
        long shift = 0;
        var moved = new List<(long Start, long Length)>(ranges.Count);
        foreach ((long start, long length) in ranges) {
            if (start == _storeOffset) {
                shift = _storeLength - length;
                moved.Add((start, _storeLength));
            } else {
                moved.Add((start > _storeOffset ? start + shift : start, length));
            }
        }
        return moved;
    }

    private void ValidateBoxes(object? value, string? claimAlgorithm, C2paFindings findings) {
        const string malformed = "The content binding is not valid.", mismatch = "The content was changed after signing.";
        if (C2paCbor.List(value, "boxes") is not { Count: > 0 } entries || entries.Any(entry => C2paCbor.List(entry, "names") is not { Count: > 0 })) {
            findings.Failure("assertion.boxesHash.malformed", malformed);
            return;
        }
        List<C2paAssetBox>? boxes = C2paAssetBoxes.Read(_asset, _format, _storeOffset, _storeLength,
            entries.SelectMany(entry => C2paCbor.List(entry, "names")!).ToList());
        if (boxes == null) {
            findings.Unverified("assertion.boxesHash.unsupported", "This verifier does not check box-by-box content bindings for this file format.");
            return;
        }
        int next = 0;
        bool foundStore = false, coversOther = false;
        foreach (object? entry in entries) {
            List<object?> names = C2paCbor.List(entry, "names")!;
            if (names.Count > boxes.Count - next) {
                findings.Failure("assertion.boxesHash.mismatch", mismatch);
                return;
            }
            List<C2paAssetBox> covered = boxes.GetRange(next, names.Count);
            next += names.Count;
            if (covered.Where((box, index) => names[index] as string != box.Name).Any()) {
                findings.Failure(boxes.Any(box => !entries.Any(item => C2paCbor.List(item, "names")!.Contains(box.Name)))
                    ? "assertion.boxesHash.unknownBox" : "assertion.boxesHash.mismatch", mismatch);
                return;
            }
            if (covered.Any(box => box.Name == "C2PA")) {
                if (covered.Count != 1 || foundStore) {
                    findings.Failure("assertion.boxesHash.malformed", malformed);
                    return;
                }
                foundStore = true;
                continue;
            }
            if (C2paCbor.Get(entry, "excluded") is true) {
                coversOther = true;
                continue;
            }
            HashAlgorithmName? algorithm = ReadAlgorithm(C2paCbor.Text(entry, "alg") ?? C2paCbor.Text(value, "alg") ?? claimAlgorithm, findings);
            if (algorithm == null) return;
            var holes = new List<(long Start, long Length)>();
            if (C2paCbor.Get(entry, "exclusions") is object exclusions) {
                if (exclusions is not List<object?> list || !TryReadBoxHoles(list, covered, holes)) {
                    findings.Failure("assertion.boxesHash.malformed", malformed);
                    return;
                }
                coversOther |= holes.Count > 0;
            }
            using IncrementalHash hash = IncrementalHash.CreateHash(algorithm.Value);
            AppendExcept(hash, covered[0].Offset, covered[covered.Count - 1].End, holes);
            if (!C2paStore.Same(hash.GetHashAndReset(), C2paCbor.Bytes(entry, "hash"))) {
                findings.Failure("assertion.boxesHash.mismatch", mismatch);
                return;
            }
        }
        if (next != boxes.Count) {
            findings.Failure("assertion.boxesHash.unknownBox", "The file contains parts that the signed content binding does not list.");
            return;
        }
        if (!foundStore) {
            findings.Failure("assertion.boxesHash.mismatch", mismatch);
            return;
        }
        if (coversOther) {
            findings.Information("assertion.boxesHash.additionalExclusionsPresent", "The signer left other parts of the file, such as metadata, out of the binding. Those parts are not protected.");
        }
        findings.Success("assertion.boxesHash.match", "The content is the one that was signed.");
    }

    private static bool TryReadBoxHoles(List<object?> exclusions, List<C2paAssetBox> covered, List<(long Start, long Length)> holes) {
        if (exclusions.Count > MaximumRanges) throw new C2paLimitException("The content binding contains too many ranges.");
        long previousEnd = covered[0].Offset;
        foreach (object? exclusion in exclusions) {
            long index = C2paCbor.Has(exclusion, "boxIndex") ? C2paCbor.Get(exclusion, "boxIndex") as long? ?? -1 : covered.Count == 1 ? 0 : -1;
            if (index < 0 || index >= covered.Count || C2paCbor.Get(exclusion, "start") is not long start ||
                C2paCbor.Get(exclusion, "length") is not long length || start < 0 || length < 0) return false;
            C2paAssetBox box = covered[(int)index];
            long size = box.End - (long)box.Offset;
            if (start > size || length > size - start || box.Offset + start < previousEnd) return false;
            holes.Add((box.Offset + start, length));
            previousEnd = box.Offset + start + length;
        }
        return true;
    }

    private void ValidateCollection(object? value, string? claimAlgorithm, C2paFindings findings) {
        const string mismatch = "The content was changed after signing.";
        if (_format != OfficeProvenanceAssetFormat.ZipPackage) {
            findings.Unverified("assertion.collectionHash.unsupported", "The credential describes a set of files, which this verifier checks only inside a ZIP package.");
            return;
        }
        HashAlgorithmName? algorithm = ReadAlgorithm(C2paCbor.Text(value, "alg") ?? claimAlgorithm, findings);
        if (algorithm == null) return;
        if (C2paCbor.List(value, "uris") is not { Count: > 0 } uris) {
            findings.Failure("assertion.collectionHash.malformed", "The content binding is not valid.");
            return;
        }
        C2paZipPackage? package = C2paZipPackage.TryRead(_asset);
        if (package == null) {
            findings.Unverified("assertion.collectionHash.unsupported", "This verifier does not check content bindings for this kind of ZIP package.");
            return;
        }
        var expected = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (object? item in uris) {
            if (C2paCbor.Text(item, "uri") is not string uri || C2paCbor.Bytes(item, "hash") is not byte[] hash) {
                findings.Failure("assertion.collectionHash.malformed", "The content binding is not valid.");
                return;
            }
            if (uri.Split('/').Any(part => part is "." or "..") || expected.ContainsKey(uri)) {
                findings.Failure("assertion.collectionHash.invalidURI", "The content binding names a file that is not allowed.");
                return;
            }
            expected.Add(uri, hash);
        }
        foreach (C2paZipEntry entry in package.Entries) {
            if (entry.IsStore) continue;
            if (!expected.TryGetValue(entry.Name, out byte[]? hash)) {
                // Folder entries carry no content; the hash of the central directory still covers them.
                if (entry.IsEmpty && entry.Name.Length > 0 && entry.Name[entry.Name.Length - 1] == '/') continue;
                findings.Failure("assertion.collectionHash.incorrectFileCount", "The package contains a file that was not signed: " + entry.Name + ".");
                return;
            }
            expected.Remove(entry.Name);
            if (!C2paStore.Same(C2paStore.Hash(_asset, entry.Offset, entry.Length, C2paCbor.Text(value, "alg") ?? claimAlgorithm, _budget), hash)) {
                findings.Failure("assertion.collectionHash.mismatch", mismatch);
                return;
            }
        }
        if (expected.Count > 0) {
            findings.Failure("assertion.collectionHash.incorrectFileCount", "A signed file is missing from the package.");
            return;
        }
        using IncrementalHash directory = IncrementalHash.CreateHash(algorithm.Value);
        AppendExcept(directory, package.DirectoryOffset, _asset.Length, new[] { ((long)package.StoreCrcOffset, 4L) });
        if (!C2paStore.Same(directory.GetHashAndReset(), C2paCbor.Bytes(value, "zip_central_directory_hash"))) {
            findings.Failure("assertion.collectionHash.mismatch", mismatch);
            return;
        }
        findings.Success("assertion.collectionHash.match", "The content is the one that was signed.");
    }
}
