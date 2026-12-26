using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Provenance;
using C2paMap = System.Collections.Generic.List<System.Collections.Generic.KeyValuePair<object, object>>;

namespace OfficeIMO.Security;

/// <summary>Encodes the CBOR values of a credential in their shortest form. Maps keep the order they are written in.</summary>
internal static class C2paCborWriter {
    /// <summary>A map from text or integer keys.</summary>
    internal static C2paMap Map(params (object Key, object? Value)[] entries) =>
        entries.Where(entry => entry.Value != null).Select(entry => new KeyValuePair<object, object>(entry.Key, entry.Value!)).ToList();

    internal static byte[] Encode(object value) {
        using var output = new MemoryStream();
        Write(output, value);
        return output.ToArray();
    }

    private static void Write(MemoryStream output, object value) {
        switch (value) {
            case long number:
                WriteHead(output, number < 0 ? 1 : 0, number < 0 ? -1 - number : number);
                break;
            case byte[] bytes:
                WriteHead(output, 2, bytes.Length);
                output.Write(bytes, 0, bytes.Length);
                break;
            case string text:
                byte[] encoded = Encoding.UTF8.GetBytes(text);
                WriteHead(output, 3, encoded.Length);
                output.Write(encoded, 0, encoded.Length);
                break;
            case C2paMap map:
                WriteHead(output, 5, map.Count);
                foreach (KeyValuePair<object, object> entry in map) {
                    Write(output, entry.Key);
                    Write(output, entry.Value);
                }
                break;
            case object[] items:
                WriteHead(output, 4, items.Length);
                foreach (object item in items) Write(output, item);
                break;
            default:
                throw new ArgumentException("This value has no CBOR form here.", nameof(value));
        }
    }

    private static void WriteHead(MemoryStream output, int major, long argument) {
        int size = argument < 24 ? 0 : argument <= byte.MaxValue ? 1 : argument <= ushort.MaxValue ? 2 : argument <= uint.MaxValue ? 4 : 8;
        output.WriteByte((byte)(major << 5 | size switch { 0 => (int)argument, 1 => 24, 2 => 25, 4 => 26, _ => 27 }));
        for (int shift = (size - 1) * 8; shift >= 0; shift -= 8) output.WriteByte((byte)(argument >> shift));
    }
}

/// <summary>An asset the signed one was made from, with its credential when it has one.</summary>
internal sealed record C2paParent(string? MediaType, C2paStore? Store, C2paFindings Findings);

/// <summary>Writes a manifest store with one new manifest behind the manifests of the parent.</summary>
internal sealed class C2paManifestWriter {
    internal const string HashAlgorithm = "sha256";
    private static readonly byte[] UuidTail = { 0x00, 0x11, 0x00, 0x10, 0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71 };
    private readonly OfficeProvenanceClaim _claim;
    private readonly C2paParent? _parent;
    private readonly C2paClaimSigner _signer;
    private readonly string _label = "urn:c2pa:" + Guid.NewGuid().ToString("D");
    private readonly string _instance = "xmp:iid:" + Guid.NewGuid().ToString("D");
    private readonly string? _sourceType;

    internal C2paManifestWriter(OfficeProvenanceClaim claim, C2paParent? parent, C2paClaimSigner signer) {
        _claim = claim;
        _parent = parent;
        _signer = signer;
        _sourceType = OfficeProvenanceSigningRules.ValidateIntent(claim, parent != null);
    }

    /// <summary>Creates the store. Without <paramref name="sign"/> it has its final size but no signature.</summary>
    internal byte[] Create(string bindingLabel, object binding, bool sign) {
        var assertions = new List<(string Label, byte[] Box)>();
        object? ingredients = null;
        if (_parent != null) {
            assertions.Add(Assertion("c2pa.ingredient.v3", CreateIngredient(_parent)));
            ingredients = C2paCborWriter.Map(("ingredients", new object[] { Reference("c2pa.assertions/c2pa.ingredient.v3", assertions[0].Box) }));
        }
        object[] actions = _claim.Actions.Select((action, index) => (object)C2paCborWriter.Map(
            ("action", OfficeProvenanceSigningRules.GetActionName(action.Kind)),
            ("digitalSourceType", index == 0 && _sourceType != null ? _sourceType
                : OfficeProvenanceDigitalSourceTypes.TryGetUri(action.DigitalSourceKind, out string? type) ? type : null),
            ("parameters", index == 0 ? ingredients : null))).ToArray();
        assertions.Add(Assertion("c2pa.actions.v2", C2paCborWriter.Map(("actions", actions))));
        assertions.Add(Assertion(bindingLabel, binding));

        byte[] claim = C2paCborWriter.Encode(C2paCborWriter.Map(
            ("instanceID", _instance),
            ("claim_generator_info", C2paCborWriter.Map(("name", _claim.ClaimGenerator))),
            ("signature", "self#jumbf=/c2pa/" + _label + "/c2pa.signature"),
            ("created_assertions", assertions.Select(item => Reference("c2pa.assertions/" + item.Label, item.Box)).ToArray()),
            ("dc:title", _claim.Title),
            ("alg", HashAlgorithm)));
        byte[] manifest = Superbox("c2ma", _label,
            Superbox("c2as", "c2pa.assertions", assertions.Select(item => item.Box).ToArray()),
            Superbox("c2cl", "c2pa.claim.v2", Box("cbor", claim)),
            Superbox("c2cs", "c2pa.signature", Box("cbor", sign ? _signer.Sign(claim) : new byte[_signer.Length])));
        IEnumerable<byte[]> earlier = _parent?.Store is C2paStore store
            ? store.Root.Children.Select(box => Box("jumb", OfficeC2paStoreLocation.Copy(store.Data, box.ContentOffset, box.End - box.ContentOffset)))
            : Enumerable.Empty<byte[]>();
        return Superbox("c2pa", "c2pa", earlier.Append(manifest).ToArray());
    }

    /// <summary>Describes the parent. What the check of its credential found is recorded, including problems.</summary>
    private static C2paMap CreateIngredient(C2paParent parent) {
        if (parent.Store is not C2paStore store) {
            return C2paCborWriter.Map(("dc:format", parent.MediaType), ("relationship", "parentOf"), ("instanceID", "xmp:iid:" + Guid.NewGuid().ToString("D")));
        }
        C2paBox manifest = store.Root.Children.Last(C2paManifest.IsManifest);
        C2paBox? signature = manifest.Child("c2pa.signature");
        C2paBox? binding = manifest.Child("c2pa.assertions")?.Children.LastOrDefault(box => box.Label.StartsWith("c2pa.hash.", StringComparison.Ordinal));
        string signatureUri = C2paStore.CreateUri(manifest.Label, "c2pa.signature");
        string Locate(C2paFinding finding) => finding.Location ?? (finding.Code.StartsWith("assertion.", StringComparison.Ordinal) && binding != null
            ? C2paStore.CreateUri(manifest.Label, "c2pa.assertions", binding.Label) : signatureUri);
        object[] Codes(IEnumerable<C2paFinding> findings, params C2paFindingKind[] kinds) => findings.Where(item => kinds.Contains(item.Unrecorded ?? item.Kind))
            .Select(item => (item.Code, Url: Locate(item))).Distinct().Select(item => (object)C2paCborWriter.Map(("code", item.Code), ("url", item.Url))).ToArray();
        C2paMap Results(IEnumerable<C2paFinding> findings) => C2paCborWriter.Map(
            ("success", Codes(findings, C2paFindingKind.Success)),
            ("informational", Codes(findings, C2paFindingKind.Information)),
            ("failure", Codes(findings, C2paFindingKind.Trust, C2paFindingKind.Unverified, C2paFindingKind.Failure)));
        C2paMap? Hashed(C2paBox? box, string url) => box == null ? null : C2paCborWriter.Map(("url", url), ("hash", store.Hash(box, HashAlgorithm)));

        // For the parent's own ingredients, only what its credential does not say already is recorded.
        object[] deltas = parent.Findings.Items.Where(item => item.Ingredient != null && (item.Unrecorded ?? item.Kind) != C2paFindingKind.Information)
            .GroupBy(item => item.Ingredient!, StringComparer.Ordinal)
            .Select(group => (object)C2paCborWriter.Map(("ingredientAssertionURI", group.Key), ("validationDeltas", Results(group)))).ToArray();
        return C2paCborWriter.Map(
            ("dc:format", parent.MediaType),
            ("relationship", "parentOf"),
            ("validationResults", C2paCborWriter.Map(
                ("activeManifest", Results(parent.Findings.Items.Where(item => item.Ingredient == null))),
                ("ingredientDeltas", deltas.Length == 0 ? null : deltas))),
            ("activeManifest", Hashed(manifest, C2paStore.CreateUri(manifest.Label))),
            ("claimSignature", Hashed(signature, signatureUri)));
    }

    private static (string, byte[]) Assertion(string label, object value) => (label, Superbox("cbor", label, Box("cbor", C2paCborWriter.Encode(value))));

    private static C2paMap Reference(string path, byte[] superbox) {
        using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData(superbox, 8, superbox.Length - 8);
        return C2paCborWriter.Map(("url", "self#jumbf=" + path), ("hash", hash.GetHashAndReset()));
    }

    private static byte[] Superbox(string type, string label, params byte[][] content) {
        byte[] name = Encoding.UTF8.GetBytes(label);
        // The type, flags for a label that can be asked for, and the label.
        byte[] description = Join(Encoding.ASCII.GetBytes(type), UuidTail, new byte[] { 3 }, name, new byte[1]);
        return Box("jumb", new[] { Box("jumd", description) }.Concat(content).ToArray());
    }

    internal static byte[] Box(string type, params byte[][] content) {
        byte[] box = Join(new[] { new byte[4], Encoding.ASCII.GetBytes(type) }.Concat(content).ToArray());
        OfficeProvenanceBinary.WriteUInt32(box, 0, (uint)box.Length, littleEndian: false);
        return box;
    }

    internal static byte[] Join(params byte[][] parts) {
        var joined = new byte[parts.Sum(part => (long)part.Length)];
        int offset = 0;
        foreach (byte[] part in parts) {
            Buffer.BlockCopy(part, 0, joined, offset, part.Length);
            offset += part.Length;
        }
        return joined;
    }
}
