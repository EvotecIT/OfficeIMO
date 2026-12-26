namespace OfficeIMO.Security;

/// <summary>What a validation finding means for the verdict, from best to worst.</summary>
internal enum C2paFindingKind {
    Success,
    Information,
    /// <summary>The signer or its time cannot be tied to a supplied trust anchor.</summary>
    Trust,
    /// <summary>Something this verifier does not check, so the credential cannot be called valid.</summary>
    Unverified,
    Failure
}

/// <param name="Kind">Meaning for the verdict.</param>
/// <param name="Code">Status code.</param>
/// <param name="Explanation">Text for people.</param>
/// <param name="Location">URI of the part of the credential it concerns, when that is known.</param>
/// <param name="Ingredient">URI of the record of an ingredient, when it concerns the ingredient's credential.</param>
/// <param name="Unrecorded">Meaning for an earlier credential that no later one has recorded, when it does not decide about this file.</param>
internal readonly record struct C2paFinding(C2paFindingKind Kind, string Code, string Explanation, string? Location = null, string? Ingredient = null, C2paFindingKind? Unrecorded = null) {
    public override string ToString() => Code + ": " + Explanation;
}

/// <summary>Collects findings and derives the verdict. Codes are the status codes of the C2PA specification where it defines one.</summary>
internal sealed class C2paFindings {
    private const int MaximumFindings = 256;
    private readonly List<C2paFinding> _items = new();

    internal IReadOnlyList<C2paFinding> Items => _items;
    /// <summary>What the next findings concern.</summary>
    internal string? Location { get; set; }

    internal void Success(string code, string explanation) => Add(new C2paFinding(C2paFindingKind.Success, code, explanation, Location));
    internal void Information(string code, string explanation) => Add(new C2paFinding(C2paFindingKind.Information, code, explanation, Location));
    internal void Trust(string code, string explanation) => Add(new C2paFinding(C2paFindingKind.Trust, code, explanation, Location));
    internal void Unverified(string code, string explanation) => Add(new C2paFinding(C2paFindingKind.Unverified, code, explanation, Location));
    internal void Failure(string code, string explanation) => Add(new C2paFinding(C2paFindingKind.Failure, code, explanation, Location));

    internal void Add(C2paFinding finding) {
        if (_items.Contains(finding)) return;
        if (_items.Count >= MaximumFindings) throw new C2paLimitException("The credential produces more findings than the verifier reports.");
        _items.Add(finding);
    }

    internal bool Has(C2paFindingKind kind) => _items.Any(item => item.Kind == kind);
    internal bool Has(string code) => _items.Any(item => string.Equals(item.Code, code, StringComparison.Ordinal));
}

/// <summary>A size, count or work limit was reached. The verdict is then indeterminate, never valid.</summary>
internal sealed class C2paLimitException : Exception {
    internal C2paLimitException(string message) : base(message) { }
}

/// <summary>Bounds the hashing and public-key work one file can cause.</summary>
internal sealed class C2paWorkBudget {
    private long _hashedBytes;
    private int _signatureChecks = 2_000;
    private readonly CancellationToken _cancellationToken;

    /// <param name="assetLength">Length of the checked file, which can be hashed whole and block by block.</param>
    /// <param name="cancellationToken">Ends the check.</param>
    internal C2paWorkBudget(long assetLength, CancellationToken cancellationToken) {
        _hashedBytes = 4L * 1024 * 1024 * 1024 + 3 * assetLength;
        _cancellationToken = cancellationToken;
    }

    internal CancellationToken CancellationToken => _cancellationToken;

    internal void Hash(long bytes) {
        _cancellationToken.ThrowIfCancellationRequested();
        _hashedBytes -= bytes;
        if (_hashedBytes < 0) throw new C2paLimitException("The credential asks for more hashing than the verifier allows.");
    }

    internal void SignatureCheck() {
        _cancellationToken.ThrowIfCancellationRequested();
        if (--_signatureChecks < 0) throw new C2paLimitException("The credential asks for more signature checks than the verifier allows.");
    }
}
