using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>One assertion a claim refers to.</summary>
internal sealed class C2paAssertion {
    internal C2paAssertion(string label, C2paBox? box, object? value, bool isRedacted) {
        Label = label;
        Kind = OfficeC2paManifestStore.BaseLabel(label);
        Box = box;
        Value = value;
        IsRedacted = isRedacted;
    }

    internal string Label { get; }
    /// <summary>The label without version and instance suffix, for example <c>c2pa.ingredient</c>.</summary>
    internal string Kind { get; }
    internal C2paBox? Box { get; }
    /// <summary>The decoded CBOR value, or null for other content and for redacted assertions.</summary>
    internal object? Value { get; }
    internal bool IsRedacted { get; }
    internal bool IsHardBinding => Kind is "c2pa.hash.data" or "c2pa.hash.boxes" or "c2pa.hash.collection.data" or "c2pa.hash.bmff";
    internal string? Relationship => C2paCbor.Text(Value, "relationship");
    /// <summary>The reference to the ingredient's own manifest, under its version 3 or its older field name.</summary>
    internal object? IngredientManifest => C2paCbor.Get(Value, "activeManifest") ?? C2paCbor.Get(Value, "c2pa_manifest");
}

/// <summary>A manifest whose claim could be read. Reading it proves nothing yet.</summary>
internal sealed class C2paManifest {
    private const string ClaimLabel = "c2pa.claim";

    private C2paManifest(C2paBox box, C2paBox claimBox, object claim, List<(object? Reference, string[]? Path)> references) {
        Box = box;
        ClaimBox = claimBox;
        Claim = claim;
        References = references;
    }

    internal C2paBox Box { get; }
    internal C2paBox ClaimBox { get; }
    internal object Claim { get; }
    internal string Label => Box.Label;
    internal bool IsUpdate => Box.Uuid == "c2um";
    internal bool IsVersion2 => ClaimBox.Label == "c2pa.claim.v2";
    internal string? Algorithm => C2paCbor.Text(Claim, "alg");
    /// <summary>The claim's assertion references in claim order, with the store path each one names.</summary>
    internal List<(object? Reference, string[]? Path)> References { get; }

    internal static bool IsManifest(C2paBox box) => box.Uuid is "c2ma" or "c2um" or "c2md" or "c2cm";

    /// <summary>Reads a manifest's claim and reports the first reason why it cannot be used.</summary>
    internal static C2paManifest? TryRead(C2paStore store, C2paBox box, C2paFindings findings) {
        if (box.Uuid == "c2cm") {
            findings.Unverified("manifest.compressed", "The credential uses a compressed manifest, which this verifier does not read.");
            return null;
        }
        List<C2paBox> claims = box.Children.Where(child => child.Uuid == "c2cl").ToList();
        if (claims.Count == 0) {
            findings.Failure("claim.missing", "The credential contains no claim.");
            return null;
        }
        if (claims.Count > 1) {
            findings.Failure("claim.multiple", "The credential contains more than one claim.");
            return null;
        }
        // The type of the assertion store is not signed, so anything but the one expected store could hide assertions from other readers.
        List<C2paBox> assertionStores = box.Children.Where(child => child.Uuid == "c2as" || child.Label == "c2pa.assertions").ToList();
        if (assertionStores.Count != 1 || assertionStores[0].Uuid != "c2as" || assertionStores[0].Label != "c2pa.assertions") {
            findings.Failure("claim.malformed", "The credential does not have exactly one list of assertions.");
            return null;
        }
        C2paBox claimBox = claims[0];
        if (claimBox.Label is not (ClaimLabel or "c2pa.claim.v2")) {
            findings.Unverified("claim.unsupported", "The credential uses a claim version this verifier does not know.");
            return null;
        }
        if (store.DecodeCbor(claimBox) is not Dictionary<object, object?> claim) {
            findings.Failure("claim.cbor.invalid", "The claim cannot be read.");
            return null;
        }

        bool version2 = claimBox.Label != ClaimLabel;
        string[] required = version2
            ? new[] { "instanceID", "signature", "created_assertions", "claim_generator_info" }
            : new[] { "signature", "assertions" };
        string[] lists = version2 ? new[] { "created_assertions", "gathered_assertions" } : new[] { "assertions" };
        var references = new List<(object?, string[]?)>();
        bool wellFormed = required.All(claim.ContainsKey) &&
            (!version2 || C2paCbor.Text(C2paCbor.Get(claim, "claim_generator_info"), "name") != null);
        foreach (string field in lists) {
            object? value = C2paCbor.Get(claim, field);
            if (value is not List<object?> items) {
                wellFormed &= value == null && !required.Contains(field);
                continue;
            }
            foreach (object? item in items) references.Add((item, C2paStore.SplitUri(C2paCbor.Text(item, "url"), box.Label)));
        }
        if (!wellFormed) {
            findings.Failure("claim.malformed", "The claim lacks required fields.");
            return null;
        }
        return new C2paManifest(box, claimBox, claim, references);
    }

    /// <summary>The store paths of the assertions this claim redacts in earlier manifests.</summary>
    internal IEnumerable<string[]?> Redactions() =>
        (C2paCbor.List(Claim, "redacted_assertions") ?? new List<object?>()).Select(uri => C2paStore.SplitUri(uri as string, Label));
}
