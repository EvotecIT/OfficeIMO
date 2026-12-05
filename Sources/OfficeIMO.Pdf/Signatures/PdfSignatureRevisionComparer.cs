using System.Diagnostics;

namespace OfficeIMO.Pdf;

internal sealed class PdfSignatureRevisionComparer {
    private readonly byte[] _pdf;
    private readonly PdfReadDocument _current;
    private readonly CancellationToken _token;
    private readonly Stopwatch _timer = new();
    private readonly Lazy<int[]> _revisionEnds;
    private readonly Lazy<Dictionary<int, ObjectOwners>> _currentOwners;
    private long _remainingBytes;
    private long _remainingObjectVisits;

    internal PdfSignatureRevisionComparer(byte[] pdf, PdfReadDocument current, CancellationToken token) {
        _pdf = pdf;
        _current = current;
        _token = token;
        _remainingBytes = current.ReadOptions.Limits.MaxInputBytes;
        _remainingObjectVisits = 2L * current.ReadOptions.Limits.MaxIndirectObjects;
        _revisionEnds = new Lazy<int[]>(() => CanCompare(pdf, current) ? PdfSyntax.GetHistoricalRevisionEnds(pdf, current, token) : Array.Empty<int>());
        _currentOwners = new Lazy<Dictionary<int, ObjectOwners>>(() => ReadOwners(current));
    }

    internal PdfSignatureRevisionChanges? Compare(PdfSignatureInfo signature, int signedEnd) {
        _timer.Start();
        try {
            return CompareCore(signature, signedEnd);
        } finally {
            _timer.Stop();
        }
    }

    private PdfSignatureRevisionChanges? CompareCore(PdfSignatureInfo signature, int signedEnd) {
        // Source offsets do not distinguish members selected from the same object stream.
        if (!IsHistoricalBoundary(signedEnd) || signedEnd > _remainingBytes) return null;
        CheckBudget();
        _remainingBytes -= signedEnd;
        PdfReadDocument signed = PdfReadDocument.OpenBorrowed(_pdf.AsMemory(0, signedEnd), _current.ReadOptions, _token);
        if (!CanCompare(_pdf.AsMemory(0, signedEnd), signed)) return null;
        if (!signed.Objects.TryGetValue(signature.ObjectNumber, out var signedDefinition) ||
            !_current.Objects.TryGetValue(signature.ObjectNumber, out var currentDefinition) ||
            signedDefinition.SourceOffset != currentDefinition.SourceOffset || signedDefinition.Generation != currentDefinition.Generation ||
            !HasExactSignedRange(signedDefinition, signature.ByteRangeValues)) return null;

        if (!signed.Security.Signatures.Any(candidate => candidate.ObjectNumber == signature.ObjectNumber)) return null;

        long visits = (long)signed.Objects.Count + _current.Objects.Count;
        if (visits > _remainingObjectVisits) return null;
        _remainingObjectVisits -= visits;

        var signedOwners = ReadOwners(signed);
        var changes = new List<PdfSignatureRevisionChange>();
        int? certificationLevel = signed.Security.DocMDPSignatureObjectNumber == signature.ObjectNumber
            ? signed.Security.DocMDPPermissionLevel : null;
        bool forbidden = false;
        foreach (int number in signed.Objects.Keys.Union(_current.Objects.Keys).OrderBy(static number => number)) {
            CheckBudget();
            signed.Objects.TryGetValue(number, out var previous);
            _current.Objects.TryGetValue(number, out var current);
            if (!TryGetLocation(previous, out var previousLocation) || !TryGetLocation(current, out var currentLocation)) return null;
            if (previousLocation == currentLocation) continue;
            signedOwners.TryGetValue(number, out var before);
            _currentOwners.Value.TryGetValue(number, out var after);
            var kind = previous is null ? PdfSignatureRevisionChangeKind.Added : current is null
                ? PdfSignatureRevisionChangeKind.Removed : PdfSignatureRevisionChangeKind.Replaced;
            changes.Add(new PdfSignatureRevisionChange(number, kind, PageNumbers(before), PageNumbers(after),
                before?.Field, after?.Field, before?.Annotation == true || after?.Annotation == true));
            // A modified page content definition can be benign (e.g. recompression). Reserve a
            // forbidden result for a direct, observed change to a page's effective rotation.
            if (certificationLevel is >= 1 and <= 3 && before?.Rotation is int oldRotation &&
                after?.Rotation is int newRotation && oldRotation != newRotation) forbidden = true;
        }
        CheckBudget();
        return new PdfSignatureRevisionChanges(signedEnd, certificationLevel,
            ReadTrailerIdentity(signed, "Root") != ReadTrailerIdentity(_current, "Root"),
            ReadTrailerIdentity(signed, "Info") != ReadTrailerIdentity(_current, "Info"), forbidden
            ? PdfSignatureMutationPermissionStatus.Forbidden
            : PdfSignatureMutationPermissionStatus.Indeterminate, changes.AsReadOnly());
    }

    private (int Number, int Generation)? ReadTrailerIdentity(PdfReadDocument document, string key) {
        PdfReference? reference = PdfSyntax.ReadTrailerReference(document.TrailerRaw, key, document.ReadOptions.Limits, _token);
        return reference is null ? null : (reference.ObjectNumber, reference.Generation);
    }

    private static bool HasExactSignedRange(PdfIndirectObject definition, IReadOnlyList<long> byteRange) {
        if (definition.Value is not PdfDictionary dictionary || dictionary.HasIncompleteSyntax ||
            dictionary.Get<PdfArray>("ByteRange") is not { Items.Count: 4 } range ||
            dictionary.Get<PdfStringObj>("Contents") is not { EncodedTokenOffset: int offset, EncodedTokenLength: int length } ||
            offset != byteRange[1] || (long)offset + length != byteRange[2]) return false;
        for (int index = 0; index < byteRange.Count; index++) {
            if (range.Items[index] is not PdfNumber number || number.Value != byteRange[index]) return false;
        }
        return true;
    }

    private bool CanCompare(ReadOnlyMemory<byte> bytes, PdfReadDocument document) =>
        !document.Security.HasEncryption && !document.Security.HasXrefStreams && !document.Security.HasObjectStreams &&
        !document.RepairReport.HasRepairs && PdfSyntax.HasVerifiedClassicObjectLocations(bytes, document, _token);

    private bool IsHistoricalBoundary(int signedEnd) {
        foreach (int end in _revisionEnds.Value) {
            CheckBudget();
            if (end > signedEnd) continue;
            int position = end;
            while (position < signedEnd && _pdf[position] is 0 or 9 or 10 or 12 or 13 or 32) {
                if ((position & 0xFFFF) == 0) CheckBudget();
                position++;
            }
            if (position == signedEnd) return true;
        }
        return false;
    }

    private static bool TryGetLocation(PdfIndirectObject? item, out (int Offset, int Generation)? location) {
        location = item is null ? null : (item.SourceOffset, item.Generation);
        return item is null || item.SourceOffset >= 0;
    }

    private Dictionary<int, ObjectOwners> ReadOwners(PdfReadDocument document) {
        var owners = new Dictionary<int, ObjectOwners>();
        for (int index = 0; index < document.Pages.Count; index++) {
            CheckBudget();
            PdfReadPage page = document.Pages[index];
            int pageNumber = index + 1;
            AddPage(page.ObjectNumber, pageNumber).Rotation = page.GetRotationDegrees();
            foreach (var annotation in page.GetAnnotationsUnchecked(_token)) {
                if (annotation.ObjectNumber is int number) AddPage(number, pageNumber).Annotation = true;
            }
            if (page.PageDictionary.Items.TryGetValue("Contents", out var content)) {
                if (content is PdfReference reference && TryResolve(reference, out var target)) {
                    AddPage(reference.ObjectNumber, pageNumber);
                    content = target.Value;
                }
                if (content is PdfArray array) {
                    foreach (var item in array.Items) {
                        CheckBudget();
                        if (item is PdfReference stream && TryResolve(stream, out _)) AddPage(stream.ObjectNumber, pageNumber);
                    }
                }
            }
        }
        foreach (PdfFormField field in document.FormFields) {
            CheckBudget();
            if (field.ObjectNumber is int number) {
                var owner = GetOwners(number);
                owner.Field = field.Name;
                foreach (int page in field.PageNumbers) owner.Pages.Add(page);
            }
            foreach (var widget in field.Widgets) {
                CheckBudget();
                if (widget.ObjectNumber is int widgetNumber) GetOwners(widgetNumber).Field = field.Name;
            }
        }
        return owners;

        bool TryResolve(PdfReference reference, out PdfIndirectObject target) =>
            document.Objects.TryGetValue(reference.ObjectNumber, out target!) && target.Generation == reference.Generation;

        ObjectOwners AddPage(int number, int page) {
            ObjectOwners owner = GetOwners(number);
            owner.Pages.Add(page);
            return owner;
        }
        ObjectOwners GetOwners(int number) {
            if (!owners.TryGetValue(number, out var owner)) owners.Add(number, owner = new ObjectOwners());
            return owner;
        }
    }

    private void CheckBudget() {
        _token.ThrowIfCancellationRequested();
        TimeSpan limit = _current.ReadOptions.Limits.MaxObjectParsingTime;
        if (_timer.Elapsed > limit) throw PdfReadLimitException.Create(PdfReadLimitKind.ObjectParsingTime,
            (long)limit.TotalMilliseconds, (long)_timer.Elapsed.TotalMilliseconds);
    }

    private static IReadOnlyList<int> PageNumbers(ObjectOwners? owner) => owner is null
        ? Array.Empty<int>() : Array.AsReadOnly(owner.Pages.ToArray());

    private sealed class ObjectOwners {
        internal SortedSet<int> Pages { get; } = new();
        internal string? Field { get; set; }
        internal bool Annotation { get; set; }
        internal int? Rotation { get; set; }
    }
}
