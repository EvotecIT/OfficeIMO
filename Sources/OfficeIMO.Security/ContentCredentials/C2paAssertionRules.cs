using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Checks the content of the standard assertions of one manifest whose hashes already matched.</summary>
internal sealed class C2paAssertionRules {
    private const int MaximumWalkDepth = 32;
    // Fields that hold references with rules of their own, or that validators must leave alone.
    private static readonly HashSet<string> SkippedFields = new(StringComparer.Ordinal) {
        "metadata", "activeManifest", "c2pa_manifest", "claimSignature", "validationResults", "validationStatus"
    };
    private static readonly HashSet<string> UpdateActions = new(StringComparer.Ordinal) {
        "c2pa.edited.metadata", "c2pa.opened", "c2pa.published", "c2pa.redacted"
    };
    private readonly C2paStore _store;
    private readonly C2paManifest _manifest;
    private readonly List<C2paAssertion> _assertions;
    private readonly HashSet<string> _redacted;
    private readonly C2paFindings _findings;

    internal C2paAssertionRules(C2paStore store, C2paManifest manifest, List<C2paAssertion> assertions, HashSet<string> redacted, C2paFindings findings) {
        _store = store;
        _manifest = manifest;
        _assertions = assertions;
        _redacted = redacted;
        _findings = findings;
    }

    internal void Validate() {
        ValidateReferences(C2paCbor.Get(_manifest.Claim, "claim_generator_info"), 0);
        ValidateActions();
        foreach (C2paAssertion assertion in _assertions) {
            if (assertion.IsRedacted) continue;
            if (assertion.Label.StartsWith("c2pa.", StringComparison.Ordinal)) ValidateReferences(assertion.Value, 0);
            switch (assertion.Kind) {
                case "c2pa.cloud-data":
                    if (!C2paCbor.Has(assertion.Value, "size") || !C2paCbor.Has(assertion.Value, "location") ||
                        C2paCbor.Text(assertion.Value, "label") is not string label || IsEmbeddedOnly(label)) {
                        _findings.Failure("assertion.cloud-data.malformed", "A reference to online data is not valid.");
                    } else {
                        _findings.Information("assertion.inaccessible", "The credential refers to online data ('" + label + "'), which was not downloaded.");
                    }
                    break;
                case "c2pa.external-reference":
                    object? location = C2paCbor.Get(assertion.Value, "location");
                    if (C2paCbor.Text(location, "url") == null || C2paCbor.Has(location, "alg") != C2paCbor.Has(location, "hash") ||
                        C2paCbor.Text(assertion.Value, "label") is string external && IsEmbeddedOnly(external)) {
                        _findings.Failure("assertion.external-reference.malformed", "A reference to online data is not valid.");
                    } else {
                        _findings.Information("assertion.inaccessible", "The credential refers to online data, which was not downloaded.");
                    }
                    break;
                case "c2pa.time-stamp":
                    if (assertion.Value is not Dictionary<object, object?> { Count: > 0 }) {
                        _findings.Failure("assertion.timestamp.malformed", "A timestamp assertion cannot be read.");
                    }
                    break;
                case "c2pa.session-keys":
                case "c2pa.alternative-content-representation":
                    _findings.Unverified("assertion.unsupported", "This verifier does not check '" + assertion.Label + "'.");
                    break;
            }
        }
    }

    private static bool IsEmbeddedOnly(string label) =>
        OfficeC2paManifestStore.BaseLabel(label) is "c2pa.actions" or "c2pa.cloud-data" or "c2pa.external-reference" or "c2pa.ingredient" or
            "c2pa.hash.bmff" or "c2pa.hash.boxes" or "c2pa.hash.collection.data" or "c2pa.hash.data" or "c2pa.hash.multi-asset";

    /// <summary>Compares every hashed reference inside a standard assertion with the box it names.</summary>
    private void ValidateReferences(object? value, int depth) {
        if (depth > MaximumWalkDepth) return; // The CBOR reader already refuses deeper values.
        if (value is List<object?> list) {
            foreach (object? item in list) ValidateReferences(item, depth + 1);
            return;
        }
        if (value is not Dictionary<object, object?> map) return;
        if (C2paCbor.Text(map, "url") is string url && url.StartsWith("self#", StringComparison.Ordinal)) {
            string[]? path = C2paStore.SplitUri(url, _manifest.Label);
            if (path != null && _redacted.Contains(string.Join("/", path))) return;
            C2paBox? target = _store.Resolve(path);
            if (target == null) {
                _findings.Failure("hashedURI.missing", "The credential refers to a part of itself that is missing.");
            } else {
                string? algorithm = C2paCbor.Text(map, "alg") ?? _manifest.Algorithm;
                if (!C2paStore.Same(_store.Hash(target, algorithm), ReadHash(map))) {
                    _findings.Failure("hashedURI.mismatch", "'" + target.Label + "' was changed after signing.");
                }
            }
            return;
        }
        foreach (KeyValuePair<object, object?> field in map) {
            if (field.Key is not string key || !SkippedFields.Contains(key)) ValidateReferences(field.Value, depth + 1);
        }
    }

    /// <summary>Files in circulation also write the hash inside action parameters as a list of numbers.</summary>
    private static byte[]? ReadHash(object map) => C2paCbor.Get(map, "hash") is List<object?> { Count: <= 64 } numbers &&
        numbers.All(number => number is long and >= 0 and <= byte.MaxValue)
        ? numbers.Select(number => (byte)(long)number!).ToArray() : C2paCbor.Bytes(map, "hash");

    private void ValidateActions() {
        int originAssertions = 0;
        bool first = true;
        foreach (C2paAssertion assertion in _assertions.Where(assertion => assertion.Kind == "c2pa.actions" && !assertion.IsRedacted)) {
            if (C2paCbor.List(assertion.Value, "actions") is not List<object?> actions) {
                _findings.Failure("assertion.action.malformed", "The record of actions is not valid.");
                continue;
            }
            bool describesOrigin = false;
            for (int index = 0; index < actions.Count; index++) {
                object? action = actions[index];
                if (C2paCbor.Text(action, "action") is not string name) {
                    _findings.Failure("assertion.action.malformed", "The record of actions is not valid.");
                    continue;
                }
                if (name is "c2pa.created" or "c2pa.opened") {
                    describesOrigin = true;
                    if (_manifest.IsVersion2 && (!first || index != 0)) {
                        _findings.Failure("assertion.action.malformed", "The record of how the content began is not the first action.");
                    }
                }
                if (_manifest.IsUpdate && !UpdateActions.Contains(name)) {
                    _findings.Failure("manifest.update.invalid", "An update to a credential records an action that is not allowed there.");
                }
                ValidateAction(name, C2paCbor.Get(action, "parameters"));
            }
            if (describesOrigin) originAssertions++;
            first = false;
        }
        // Not after another failure: the record may be one of the assertions that could not be used.
        if (_manifest.IsVersion2 && !_manifest.IsUpdate && originAssertions != 1 && !_findings.Has(C2paFindingKind.Failure)) {
            _findings.Failure("assertion.action.malformed", "The credential does not record once whether the content was created or opened.");
        }
    }

    private void ValidateAction(string name, object? parameters) {
        string? relationship = name switch {
            "c2pa.opened" or "c2pa.transcoded" or "c2pa.repackaged" => "parentOf",
            "c2pa.placed" or "c2pa.removed" => "componentOf",
            _ => null
        };
        if (relationship != null) {
            object? single = C2paCbor.Get(parameters, "ingredient");
            List<object?> references = C2paCbor.List(parameters, "ingredients") ?? (single == null ? new List<object?>() : new List<object?> { single });
            bool required = name is "c2pa.opened" or "c2pa.placed" or "c2pa.removed";
            bool resolved = true, matches = references.Count > 0 || !required;
            foreach (object? reference in references) {
                C2paAssertion? ingredient = FindIngredient(reference, inEarlierManifest: name == "c2pa.removed");
                resolved &= ingredient != null;
                matches &= ingredient != null && (ingredient.IsRedacted || ingredient.Relationship == relationship);
            }
            matches &= name != "c2pa.opened" || references.Count == 1;
            // Version 1 files in circulation, the official test files among them, leave the ingredient out or name one with
            // another role. That says nothing about tampering, so it is only reported for them.
            if (!resolved || !matches && _manifest.IsVersion2) {
                _findings.Failure("assertion.action.ingredientMismatch", "An action refers to an ingredient that does not match it.");
            } else if (!matches) {
                _findings.Information("assertion.action.ingredientMismatch", "An action does not say clearly which ingredient it used.");
            }
        }
        if (name == "c2pa.redacted" && C2paStore.SplitUri(C2paCbor.Text(parameters, "redacted"), _manifest.Label) == null) {
            _findings.Failure("assertion.action.redactionMismatch", "An action does not say what it removed.");
        }
        if (name is "c2pa.watermarked" or "c2pa.watermarked.bound" && !_assertions.Any(assertion => assertion.Kind == "c2pa.soft-binding")) {
            if (_manifest.IsVersion2) _findings.Failure("assertion.action.softBindingMissing", "The credential records a watermark without describing it.");
        }
        if (C2paCbor.Has(parameters, "relatedAssertions") && (C2paCbor.List(parameters, "relatedAssertions") is not { Count: > 0 } related ||
            related.Any(reference => FindAssertion(reference) is not { Kind: not ("c2pa.ingredient" or "c2pa.actions") }))) {
            _findings.Failure("assertion.action.malformed", "An action refers to an assertion that does not exist or is not allowed there.");
        }
    }

    private C2paAssertion? FindAssertion(object? reference) {
        string[]? path = C2paStore.SplitUri(C2paCbor.Text(reference, "url"), _manifest.Label);
        return path is { Length: 3 } && path[0] == _manifest.Label && path[1] == "c2pa.assertions"
            ? _assertions.FirstOrDefault(assertion => assertion.Label == path[2]) : null;
    }

    private C2paAssertion? FindIngredient(object? reference, bool inEarlierManifest) {
        C2paAssertion? assertion = FindAssertion(reference);
        if (assertion == null && (inEarlierManifest || !_manifest.IsVersion2)) {
            string[]? path = C2paStore.SplitUri(C2paCbor.Text(reference, "url"), _manifest.Label);
            if (path is not { Length: 3 }) return null;
            bool redacted = _redacted.Contains(string.Join("/", path));
            C2paBox? box = _store.Resolve(path);
            if (box == null && !redacted) return null;
            assertion = new C2paAssertion(path[2], box, redacted ? null : _store.DecodeCbor(box!), redacted);
        }
        return assertion?.Kind == "c2pa.ingredient" ? assertion : null;
    }
}
