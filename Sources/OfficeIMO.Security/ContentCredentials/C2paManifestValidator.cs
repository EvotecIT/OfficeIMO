using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>
/// Validates the active manifest of a store and, through its ingredient references, the manifests before it, following
/// chapter 15 of the C2PA 2.4 specification.
/// </summary>
internal sealed class C2paManifestValidator {
    private const int MaximumDepth = 32;
    private const int MaximumManifests = 256;
    private const int MaximumReferences = 20_000;
    private const int MaximumCborItems = 1_000_000;
    private readonly C2paStore _store;
    private readonly C2paTrust _trust;
    private readonly C2paContentBinding _binding;
    private readonly C2paWorkBudget _budget;
    private readonly DateTime _now;
    private readonly HashSet<string> _redacted = new(StringComparer.Ordinal);
    private readonly HashSet<string> _redactedManifests = new(StringComparer.Ordinal);
    private readonly Dictionary<string, List<byte[]>> _timestamps = new(StringComparer.Ordinal);
    private readonly List<byte[]> _ocspResponses = new();
    private readonly Dictionary<string, HashSet<string>> _ingredients = new(StringComparer.Ordinal);
    private readonly Dictionary<string, C2paManifest?> _lineage = new(StringComparer.Ordinal);
    private readonly Dictionary<string, C2paFindings> _validated = new(StringComparer.Ordinal);
    private readonly HashSet<string> _open = new(StringComparer.Ordinal);
    private int _references;

    internal C2paManifestValidator(C2paStore store, C2paTrust trust, C2paContentBinding binding, C2paWorkBudget budget, DateTime now) {
        _store = store;
        _trust = trust;
        _binding = binding;
        _budget = budget;
        _now = now;
    }

    internal void Validate(C2paFindings findings) {
        List<C2paBox> manifests = _store.Root.Children.Where(C2paManifest.IsManifest).ToList();
        if (manifests.Count == 0) {
            findings.Failure("claim.missing", "The credential contains no manifest.");
            return;
        }
        if (manifests.Select(manifest => manifest.Label).Distinct(StringComparer.Ordinal).Count() != manifests.Count) {
            findings.Failure("claim.multiple", "Two manifests in the credential use the same identifier.");
            return;
        }
        C2paManifest? active = C2paManifest.TryRead(_store, manifests[manifests.Count - 1], findings);
        if (active == null) return;
        CollectLineage(active, 0);
        CollectRedactions();
        _open.Add(active.Label);
        List<C2paAssertion> assertions = ValidateManifest(active, findings, 0);
        ValidateBinding(active, assertions, findings);
    }

    /// <summary>
    /// Gathers what later manifests say about earlier ones: redactions, timestamps and certificate status. Nothing here is
    /// trusted yet. Timestamps and OCSP responses carry their own signatures, and redactions only ever add requirements.
    /// </summary>
    private void CollectLineage(C2paManifest manifest, int depth) {
        if (depth > MaximumDepth) throw new C2paLimitException("The credential's history is nested too deeply.");
        if (_ingredients.ContainsKey(manifest.Label)) return;
        if (_ingredients.Count >= MaximumManifests) throw new C2paLimitException("The credential's history contains too many manifests.");
        HashSet<string> ingredients = _ingredients[manifest.Label] = new HashSet<string>(StringComparer.Ordinal);
        _lineage[manifest.Label] = manifest;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach ((_, string[]? path) in manifest.References) {
            if (++_references > MaximumReferences) throw new C2paLimitException("The credential contains too many references.");
            if (path is not { Length: 3 } || path[0] != manifest.Label || !seen.Add(string.Join("/", path)) || _store.Resolve(path) is not C2paBox box) continue;
            string kind = OfficeC2paManifestStore.BaseLabel(path[2]);
            if (kind is not ("c2pa.ingredient" or "c2pa.time-stamp" or "c2pa.certificate-status")) continue;
            object? value = _store.DecodeCbor(box);
            if (kind == "c2pa.time-stamp" && value is Dictionary<object, object?> tokens) {
                foreach (KeyValuePair<object, object?> token in tokens) {
                    if (token.Key is not string label || token.Value is not byte[] encoded) continue;
                    if (!_timestamps.TryGetValue(label, out List<byte[]>? list)) _timestamps[label] = list = new List<byte[]>();
                    if (list.Count < MaximumDepth) list.Add(encoded);
                }
            } else if (kind == "c2pa.certificate-status") {
                _ocspResponses.AddRange((C2paCbor.List(value, "ocspVals") ?? new List<object?>()).OfType<byte[]>());
                if (_ocspResponses.Count > C2paClaimSignature.MaximumOcspResponses) throw new C2paLimitException("The credential carries too many OCSP responses.");
            } else if (kind == "c2pa.ingredient" && ResolveIngredient(manifest, new C2paAssertion(path[2], box, value, false).IngredientManifest) is C2paBox next &&
                ReadForLineage(next) is C2paManifest ingredient) {
                ingredients.Add(ingredient.Label);
                CollectLineage(ingredient, depth + 1);
            }
        }
    }

    /// <summary>
    /// A claim can remove assertions only from the manifests it builds on, directly or through others, and never from
    /// itself, a later one or a sibling.
    /// </summary>
    private void CollectRedactions() {
        foreach (string label in _ingredients.Keys) {
            List<string[]> redactions = _lineage[label]!.Redactions().Where(path => path?.Length >= 2).Select(path => path!).ToList();
            if ((_references += redactions.Count) > MaximumReferences) throw new C2paLimitException("The credential contains too many references.");
            if (redactions.Count == 0) continue;
            var reachable = new HashSet<string>(_ingredients[label], StringComparer.Ordinal);
            var pending = new Queue<string>(reachable);
            while (pending.Count > 0) {
                foreach (string next in _ingredients[pending.Dequeue()]) if (reachable.Add(next)) pending.Enqueue(next);
            }
            foreach (string[] path in redactions.Where(path => reachable.Contains(path[0]))) {
                _redacted.Add(string.Join("/", path));
                _redactedManifests.Add(path[0]);
            }
        }
    }

    /// <summary>Many references can name one manifest, so each manifest is read once.</summary>
    private C2paManifest? ReadForLineage(C2paBox box) => _lineage.TryGetValue(box.Label, out C2paManifest? known)
        ? known : _lineage[box.Label] = C2paManifest.TryRead(_store, box, new C2paFindings());

    private C2paBox? ResolveIngredient(C2paManifest manifest, object? reference) {
        string[]? path = C2paStore.SplitUri(C2paCbor.Text(reference, "url"), manifest.Label);
        return path is { Length: 1 } && _store.Resolve(path) is C2paBox box && C2paManifest.IsManifest(box) ? box : null;
    }

    /// <summary>Checks everything about a manifest except whether it belongs to the file.</summary>
    private List<C2paAssertion> ValidateManifest(C2paManifest manifest, C2paFindings findings, int depth) {
        if (depth > MaximumDepth) throw new C2paLimitException("The credential's history is nested too deeply.");
        ValidateSignature(manifest, findings);
        List<C2paAssertion> assertions = ReadAssertions(manifest, findings);
        ValidateManifestKind(manifest, assertions, findings);
        new C2paAssertionRules(_store, manifest, assertions, _redacted, findings).Validate();
        foreach (C2paAssertion assertion in assertions) {
            if (assertion.Kind == "c2pa.ingredient" && !assertion.IsRedacted) ValidateIngredient(manifest, assertion, findings, depth);
        }
        return assertions;
    }

    private void ValidateSignature(C2paManifest manifest, C2paFindings findings) {
        string[]? path = C2paStore.SplitUri(C2paCbor.Text(manifest.Claim, "signature"), manifest.Label);
        C2paBox? box = path is { Length: 2 } && path[0] == manifest.Label ? _store.Resolve(path) : null;
        if (box == null || box.Uuid != "c2cs") {
            findings.Failure("claimSignature.missing", "The claim is not signed.");
            return;
        }
        findings.Location = C2paStore.CreateUri(path!);
        IReadOnlyList<byte[]> timestamps = _timestamps.TryGetValue(manifest.Label, out List<byte[]>? list) ? list : Array.Empty<byte[]>();
        new C2paClaimSignature(_store.CopyContent(manifest.ClaimBox), _trust, findings, _budget, _now)
            .Validate(_store.DecodeCbor(box), timestamps, _ocspResponses);
        findings.Location = null;
    }

    /// <summary>Resolves the claim's assertions and compares each one with the hash the signed claim holds for it.</summary>
    private List<C2paAssertion> ReadAssertions(C2paManifest manifest, C2paFindings findings) {
        var assertions = new List<C2paAssertion>();
        var declared = new HashSet<string>(StringComparer.Ordinal);
        foreach ((object? reference, string[]? path) in manifest.References) {
            findings.Location = null;
            if (path is not { Length: 3 } || path[0] != manifest.Label || path[1] != "c2pa.assertions") {
                findings.Failure("assertion.outsideManifest", "The claim refers to an assertion outside its own manifest.");
                continue;
            }
            string label = path[2];
            findings.Location = C2paStore.CreateUri(path);
            bool repeated = !declared.Add(label); // Every reference has to match, but the assertion counts once.
            C2paBox? box = _store.Resolve(path);
            if (_redacted.Contains(string.Join("/", path))) {
                if (repeated) continue;
                if (OfficeC2paManifestStore.BaseLabel(label) == "c2pa.actions") {
                    findings.Failure("assertion.action.redacted", "A later edit removed the record of actions, which is not allowed.");
                } else if (box != null && !_store.IsZeroed(box)) {
                    findings.Failure("assertion.notRedacted", "'" + label + "' is marked as removed but is still present.");
                }
                assertions.Add(new C2paAssertion(label, box, null, true));
                continue;
            }
            if (box == null) {
                findings.Failure("assertion.missing", "'" + label + "' is missing from the credential.");
                continue;
            }
            string? algorithm = C2paCbor.Text(reference, "alg") ?? manifest.Algorithm;
            byte[]? hash = _store.Hash(box, algorithm);
            if (hash == null) {
                findings.Failure("algorithm.unsupported", "'" + label + "' uses a hash algorithm that C2PA does not allow.");
                continue;
            }
            if (!C2paStore.Same(hash, C2paCbor.Bytes(reference, "hash"))) {
                findings.Failure("assertion.hashedURI.mismatch", "'" + label + "' was changed after signing.");
                continue;
            }
            if (repeated) continue;
            object? value = null;
            if (box.Contents.Count > 0) {
                (string type, int offset, int length) = box.Contents[0];
                bool standard = label.StartsWith("c2pa.", StringComparison.Ordinal);
                if (type == "cbor" && standard && !C2paCbor.TryDecode(_store.Data, offset, length, out value, MaximumCborItems)) {
                    findings.Failure("assertion.cbor.invalid", "'" + label + "' cannot be read.");
                } else if (type == "json" && standard && !C2paJson.IsWellFormed(_store.Data, offset, length)) {
                    findings.Failure("assertion.json.invalid", "'" + label + "' cannot be read.");
                }
            }
            assertions.Add(new C2paAssertion(label, box, value, false));
        }
        findings.Location = null;

        foreach (C2paBox assertionStore in manifest.Box.Children.Where(child => child.Uuid == "c2as")) {
            foreach (C2paBox box in assertionStore.Children) {
                if (assertionStore.Label == "c2pa.assertions" && declared.Contains(box.Label)) continue;
                findings.Failure("assertion.undeclared", "'" + box.Label + "' is in the credential but not covered by the signed claim.");
            }
        }
        foreach (string[]? path in manifest.Redactions()) {
            if (path == null) findings.Failure("claim.malformed", "The claim names a removed assertion that cannot be resolved.");
            else if (path[0] == manifest.Label) findings.Failure("assertion.selfRedacted", "The claim removes one of its own assertions.");
        }
        return assertions;
    }

    private static void ValidateManifestKind(C2paManifest manifest, List<C2paAssertion> assertions, C2paFindings findings) {
        int bindings = assertions.Count(assertion => assertion.IsHardBinding);
        List<C2paAssertion> ingredients = assertions.Where(assertion => assertion.Kind == "c2pa.ingredient").ToList();
        int parents = ingredients.Count(ingredient => ingredient.Relationship == "parentOf");
        if (!manifest.IsUpdate) {
            if (bindings == 0) findings.Failure("claim.hardBindings.missing", "The credential does not say which content it belongs to.");
            if (bindings > 1) findings.Failure("assertion.multipleHardBindings", "The credential has more than one content binding.");
            if (parents > 1) findings.Failure("manifest.multipleParents", "The credential names more than one parent.");
            return;
        }
        if (ingredients.Count != 1 || parents != 1) {
            findings.Failure("manifest.update.wrongParents", "An update to a credential must have exactly one parent.");
        }
        if (bindings > 0 || assertions.Any(assertion => assertion.Kind == "c2pa.hash.multi-asset" ||
            assertion.Label.StartsWith("c2pa.thumbnail.claim", StringComparison.Ordinal))) { // A thumbnail of the parent is no new content.
            findings.Failure("manifest.update.invalid", "An update to a credential contains an assertion that is not allowed there.");
        }
    }

    private void ValidateIngredient(C2paManifest manifest, C2paAssertion assertion, C2paFindings findings, int depth) {
        if (assertion.Value is not Dictionary<object, object?> value ||
            assertion.Relationship is not ("parentOf" or "componentOf" or "inputTo") ||
            value.ContainsKey("activeManifest") && value.ContainsKey("digitalSourceType")) {
            findings.Failure("assertion.ingredient.malformed", "The record of an ingredient is not valid.");
            return;
        }
        string title = (C2paCbor.Text(value, "dc:title") ?? C2paCbor.Text(value, "title")) is string name ? "'" + name + "'" : "an ingredient";
        object? reference = assertion.IngredientManifest;
        if (reference == null) {
            if (assertion.Relationship != "inputTo") {
                findings.Information("ingredient.unknownProvenance", "The credential records " + title + " without a credential of its own.");
            }
            return;
        }
        bool version3 = value.ContainsKey("activeManifest");
        if (version3 && !value.ContainsKey("validationResults")) {
            findings.Failure("assertion.ingredient.malformed", "The record of " + title + " does not say how its credential was checked.");
        }
        C2paBox? box = ResolveIngredient(manifest, reference);
        if (box == null) {
            findings.Failure("ingredient.manifest.missing", "The earlier credential of " + title + " is missing.");
            return;
        }
        string? algorithm = C2paCbor.Text(reference, "alg") ?? manifest.Algorithm;
        if (C2paStore.Algorithm(algorithm) == null) {
            findings.Failure("algorithm.unsupported", "The record of " + title + " uses a hash algorithm that C2PA does not allow.");
            return;
        }
        byte[]? hash = C2paCbor.Bytes(reference, "hash");
        bool unchanged = C2paStore.Same(_store.Hash(box, algorithm), hash), sameClaim = !unchanged && !version3 && MatchesClaim(box, algorithm, hash);
        if (!unchanged && !sameClaim && !ValidateRedactedIngredient(manifest, box, value, version3, title, findings)) return;
        if (_open.Contains(box.Label)) {
            findings.Failure("assertion.ingredient.malformed", "The credential's history refers back to itself.");
            return;
        }

        HashSet<string> recorded = RecordedCodes(value);
        foreach (C2paFinding finding in ValidateIngredientManifest(box, depth + 1).Items) {
            string explanation = "Earlier credential of " + title + ": " + finding.Explanation;
            // The signer of this manifest vouches for an unchanged ingredient together with the problems it recorded.
            // Trust and dates of earlier signers are reported, but do not decide about this one.
            // What nobody recorded so far is passed on, so that the next signer can record it.
            C2paFindingKind? unrecorded = recorded.Contains(finding.Code) ? null
                : finding.Unrecorded ?? (finding.Kind == C2paFindingKind.Failure ? C2paFindingKind.Failure : null);
            if (finding.Kind == C2paFindingKind.Success || finding.Kind == C2paFindingKind.Information && unrecorded == null) continue;
            bool aboutSigner = finding.Kind == C2paFindingKind.Trust || finding.Code is "claimSignature.outsideValidity" or "signingCredential.ocsp.revoked";
            bool accepted = finding.Kind == C2paFindingKind.Information || aboutSigner || unchanged && finding.Code == "signingCredential.invalid" ||
                (unchanged || sameClaim) && recorded.Contains(finding.Code);
            // If only the claim is protected, someone else could have signed it again, so the signer has to be trusted.
            C2paFindingKind kind = !accepted ? finding.Kind : aboutSigner && sameClaim ? C2paFindingKind.Trust : C2paFindingKind.Information;
            findings.Add(new C2paFinding(kind, finding.Code, explanation, finding.Location,
                finding.Ingredient ?? C2paStore.CreateUri(manifest.Label, "c2pa.assertions", assertion.Label),
                kind == C2paFindingKind.Information ? unrecorded : null));
        }
    }

    /// <summary>
    /// Early files hash only the earlier claim instead of its whole manifest. The claim covers its assertions but not its
    /// signature, so the earlier content cannot change unnoticed while the earlier signer could be replaced.
    /// </summary>
    private bool MatchesClaim(C2paBox manifest, string? algorithm, byte[]? hash) {
        List<C2paBox> claims = manifest.Children.Where(child => child.Uuid == "c2cl").ToList();
        if (claims.Count != 1 || claims[0].Label != "c2pa.claim" || claims[0].Contents.Count != 1) return false;
        (_, int offset, int length) = claims[0].Contents[0];
        return C2paStore.Same(C2paStore.Hash(_store.Data, offset, length, algorithm, _budget), hash);
    }

    /// <summary>
    /// A later manifest may remove assertions from an ingredient. Its manifest hash then no longer matches, and the
    /// reference to its signature takes over.
    /// </summary>
    private bool ValidateRedactedIngredient(C2paManifest manifest, C2paBox box, object value, bool version3, string title, C2paFindings findings) {
        if (!_redactedManifests.Contains(box.Label)) {
            findings.Failure("ingredient.manifest.mismatch", "The earlier credential of " + title + " was changed after signing.");
            return false;
        }
        if (!version3) {
            findings.Unverified("ingredient.claimSignature.missing", "Parts of the earlier credential of " + title +
                " were removed, and the older record of it does not allow checking the rest.");
            return false;
        }
        object? reference = C2paCbor.Get(value, "claimSignature");
        string[]? path = C2paStore.SplitUri(C2paCbor.Text(reference, "url"), manifest.Label);
        C2paBox? signature = path is { Length: 2 } && path[0] == box.Label ? _store.Resolve(path) : null;
        if (signature == null || signature.Uuid != "c2cs") {
            findings.Failure("ingredient.claimSignature.missing", "The signature of the earlier credential of " + title + " is missing.");
            return false;
        }
        if (C2paStore.Same(_store.Hash(signature, C2paCbor.Text(reference, "alg") ?? manifest.Algorithm), C2paCbor.Bytes(reference, "hash"))) return true;
        findings.Failure("ingredient.claimSignature.mismatch", "The signature of the earlier credential of " + title + " was replaced.");
        return false;
    }

    private C2paFindings ValidateIngredientManifest(C2paBox box, int depth) {
        if (_validated.TryGetValue(box.Label, out C2paFindings? known)) return known;
        var findings = new C2paFindings();
        _open.Add(box.Label);
        C2paManifest? manifest = C2paManifest.TryRead(_store, box, findings);
        if (manifest != null) ValidateManifest(manifest, findings, depth);
        _open.Remove(box.Label);
        return _validated[box.Label] = findings;
    }

    /// <summary>The status codes the signer recorded when it checked an ingredient, including those of its own ingredients.</summary>
    private static HashSet<string> RecordedCodes(object ingredient) {
        var codes = new HashSet<string>(StringComparer.Ordinal);
        var pending = new Stack<object?>();
        pending.Push(C2paCbor.Get(ingredient, "validationResults"));
        pending.Push(C2paCbor.Get(ingredient, "validationStatus"));
        while (pending.Count > 0) {
            object? current = pending.Pop();
            if (current is List<object?> list) foreach (object? item in list) pending.Push(item);
            if (current is not Dictionary<object, object?> map) continue;
            if (C2paCbor.Text(map, "code") is string code) codes.Add(code);
            foreach (object? item in map.Values) pending.Push(item);
        }
        return codes;
    }

    /// <summary>Finds the manifest that binds the content (an update manifest leaves that to its parent) and checks the file against it.</summary>
    private void ValidateBinding(C2paManifest active, List<C2paAssertion> assertions, C2paFindings findings) {
        C2paManifest manifest = active;
        for (int depth = 0; manifest.IsUpdate; depth++) {
            C2paBox? parent = depth > MaximumDepth ? null : ResolveIngredient(manifest,
                assertions.FirstOrDefault(assertion => assertion.Kind == "c2pa.ingredient" && assertion.Relationship == "parentOf")?.IngredientManifest);
            var ignored = new C2paFindings();
            C2paManifest? next = parent == null ? null : C2paManifest.TryRead(_store, parent, ignored);
            if (next == null) {
                if (ignored.Has(C2paFindingKind.Unverified)) findings.Unverified("claim.hardBindings.missing", ignored.Items[0].Explanation);
                else findings.Failure("claim.hardBindings.missing", "The credential does not say which content it belongs to.");
                return;
            }
            manifest = next;
            assertions = ReadAssertions(manifest, ignored);
        }
        List<C2paAssertion> bindings = assertions.Where(assertion => assertion.IsHardBinding).ToList();
        if (bindings.Count != 1) {
            // The active manifest already reported this; an update's parent is only an ingredient so far.
            if (manifest != active) findings.Failure("claim.hardBindings.missing", "The credential does not say which content it belongs to.");
            return;
        }
        if (bindings[0].IsRedacted) {
            findings.Failure("assertion.dataHash.redacted", "The record that ties the credential to this file was removed.");
            return;
        }
        _binding.Validate(bindings[0], manifest.Algorithm, manifest != active,
            assertions.Any(assertion => assertion.Kind == "c2pa.hash.multi-asset"), findings);
    }
}
