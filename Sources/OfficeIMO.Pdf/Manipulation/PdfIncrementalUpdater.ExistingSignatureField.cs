using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class PdfIncrementalUpdater {
    /// <summary>An unsigned signature field that the document already has and a new signature fills.</summary>
    private sealed class ExistingSignatureField {
        internal ExistingSignatureField(PdfDictionary field, PdfReference reference) { Field = field; Reference = reference; }

        internal PdfDictionary Field { get; }
        internal PdfReference Reference { get; }
        /// <summary>The field's place on a page, which is the field itself or its only child. Null when it is on no page.</summary>
        internal PdfDictionary? Widget { get; set; }
        internal PdfReference? WidgetReference { get; set; }
        internal SignatureFieldLock? Lock { get; set; }
        /// <summary>Digest names that the field requires, or null when it leaves the choice open.</summary>
        internal IReadOnlyList<string>? RequiredDigests { get; set; }
    }

    /// <summary>What the signature must lock, with the values of the field's /Lock dictionary.</summary>
    internal sealed class SignatureFieldLock {
        internal SignatureFieldLock(string action, IReadOnlyList<string> fields, int? permission, PdfReference catalog) {
            Action = action; Fields = fields; Permission = permission; Catalog = catalog;
        }

        internal string Action { get; }
        internal IReadOnlyList<string> Fields { get; }
        internal int? Permission { get; }
        internal PdfReference Catalog { get; }
    }

    /// <summary>
    /// Finds the form field with the requested name. Returns null when the name is free, and throws when the field
    /// is of another type, is already signed, or asks for something this signature does not do.
    /// </summary>
    private static ExistingSignatureField? FindSignatureFieldToFill(Dictionary<int, PdfIndirectObject> objects, PdfDictionary catalog,
        PdfReference catalogReference, PdfExternalSignatureOptions options, PdfSignatureProfile profile, PdfReadLimits limits) {
        if (ResolveDictionary(objects, catalog.Items.TryGetValue("AcroForm", out PdfObject? form) ? form : null) is not PdfDictionary acroForm ||
            !acroForm.Items.TryGetValue("Fields", out PdfObject? fieldsObject) ||
            ResolveObject(objects, fieldsObject) is not PdfArray fields) return null;

        var matches = new List<(PdfDictionary Field, PdfReference? Reference, string? Type, bool HasValue)>();
        CollectFieldsNamed(objects, fields, options.FieldName, null, null, hasValue: false, matches, new HashSet<int>(), limits, depth: 1, options.CancellationToken);
        if (matches.Count == 0) return null;

        string name = options.FieldName;
        (PdfDictionary field, PdfReference? reference, string? type, bool hasValue) = matches[0];
        if (matches.Count > 1 || type != "Sig" || reference is null || HasNamedChild(objects, field)) {
            throw new ArgumentException("PDF already contains a form field named " + name + " that is not a single signature field.", nameof(options));
        }
        if (hasValue) throw new ArgumentException("The signature field " + name + " is already signed.", nameof(options));
        if (profile == PdfSignatureProfile.DocumentTimestamp) {
            throw new ArgumentException("The signature field " + name + " is for a person's signature. A document timestamp needs a field name of its own.", nameof(options));
        }

        var existing = new ExistingSignatureField(field, reference);
        ReadSignatureWidget(objects, existing, name);
        existing.RequiredDigests = ApplySeedValues(objects, field, options, profile);
        existing.Lock = ReadSignatureFieldLock(objects, field, catalogReference, name);
        return existing;
    }

    // A child with a name is a field of its own, so its parent is a group and not a place to sign.
    private static bool HasNamedChild(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field) =>
        field.Items.TryGetValue("Kids", out PdfObject? kidsObject) && ResolveObject(objects, kidsObject) is PdfArray kids &&
        kids.Items.Exists(kid => ResolveDictionary(objects, kid) is PdfDictionary child && !string.IsNullOrEmpty(TryReadText(objects, child, "T")));

    private static void CollectFieldsNamed(Dictionary<int, PdfIndirectObject> objects, PdfArray fields, string name, string? parentName,
        string? parentType, bool hasValue, List<(PdfDictionary, PdfReference?, string?, bool)> matches, HashSet<int> visited, PdfReadLimits limits, int depth, CancellationToken cancellationToken) {
        if (depth > limits.MaxFormFieldDepth) throw PdfReadLimit.Exceeded(nameof(limits.MaxFormFieldDepth), limits.MaxFormFieldDepth, depth);
        foreach (PdfObject item in fields.Items) {
            cancellationToken.ThrowIfCancellationRequested();
            var reference = item as PdfReference;
            if (reference is not null && !visited.Add(reference.ObjectNumber) || ResolveDictionary(objects, item) is not PdfDictionary field) continue;
            string? partialName = TryReadText(objects, field, "T");
            // A child without a name of its own is a place of its parent on a page.
            if (parentName is not null && string.IsNullOrEmpty(partialName)) continue;
            string? fullName = CombineFieldName(parentName, partialName);
            string? type = TryReadName(objects, field, "FT") ?? parentType;
            bool fieldHasValue = hasValue || HasEntry(objects, field, "V");
            if (string.Equals(fullName, name, StringComparison.Ordinal)) matches.Add((field, reference, type, fieldHasValue));
            if (field.Items.TryGetValue("Kids", out PdfObject? kidsObject) && ResolveObject(objects, kidsObject) is PdfArray kids) {
                CollectFieldsNamed(objects, kids, name, fullName, type, fieldHasValue, matches, visited, limits, depth + 1, cancellationToken);
            }
        }
    }

    private static void ReadSignatureWidget(Dictionary<int, PdfIndirectObject> objects, ExistingSignatureField existing, string name) {
        if (IsSignatureWidget(existing.Field)) {
            existing.Widget = existing.Field;
            existing.WidgetReference = existing.Reference;
            return;
        }
        if (!existing.Field.Items.TryGetValue("Kids", out PdfObject? kidsObject) ||
            ResolveObject(objects, kidsObject) is not PdfArray { Items.Count: > 0 } kids) return;
        if (kids.Items.Count > 1 || kids.Items[0] is not PdfReference reference ||
            ResolveDictionary(objects, reference) is not PdfDictionary widget || !IsSignatureWidget(widget)) {
            throw new NotSupportedException("The signature field " + name + " appears in more than one place, which a signature cannot fill.");
        }
        existing.Widget = widget;
        existing.WidgetReference = reference;
    }

    // A field without either entry is not on a page itself, but its child can be.
    private static bool IsSignatureWidget(PdfDictionary dictionary) =>
        dictionary.Get<PdfName>("Subtype")?.Name == "Widget" || dictionary.Items.ContainsKey("Rect");

    private static bool HasEntry(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) =>
        dictionary.Items.TryGetValue(key, out PdfObject? value) && ResolveObject(objects, value) is not (null or PdfNull);

    private static SignatureFieldLock? ReadSignatureFieldLock(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field,
        PdfReference catalogReference, string name) {
        if (!HasEntry(objects, field, "Lock")) return null;
        PdfDictionary? source = ResolveDictionary(objects, field.Items["Lock"]);
        string? action = source is null ? null : TryReadName(objects, source, "Action");
        IReadOnlyList<string>? fields = source is null || action == "All" ? Array.Empty<string>() : ReadTextEntries(objects, source, "Fields");
        int? permission = source is not null && HasEntry(objects, source, "P") ? ReadWholeNumber(objects, source, "P") ?? 0 : null;
        if (action is not ("All" or "Include" or "Exclude") || fields is null || action != "All" && fields.Count == 0 || permission is < 1 or > 3) {
            throw new NotSupportedException("The signature field " + name + " has a /Lock entry that cannot be read, so its lock cannot be applied.");
        }
        return new SignatureFieldLock(action, fields, permission, catalogReference);
    }

    /// <summary>
    /// Checks the signature against the constraints in the field's /SV dictionary. An entry is a constraint when its
    /// flag is set and otherwise only a suggestion, except /MDP, which always applies.
    /// </summary>
    private static IReadOnlyList<string>? ApplySeedValues(Dictionary<int, PdfIndirectObject> objects, PdfDictionary field,
        PdfExternalSignatureOptions options, PdfSignatureProfile profile) {
        if (!HasEntry(objects, field, "SV")) return null;
        string name = options.FieldName;
        PdfDictionary seed = ResolveDictionary(objects, field.Items["SV"]) ?? throw Unsupported("a seed value entry that cannot be read");
        int flags = HasEntry(objects, seed, "Ff") ? ReadWholeNumber(objects, seed, "Ff") ?? throw Unsupported("seed value flags that cannot be read") : 0;
        bool Required(int position) => (flags & (1 << (position - 1))) != 0;

        if ((flags & ~0x1FF) != 0 || Required(3) && ReadWholeNumber(objects, seed, "V") is not (>= 1 and <= 3)) throw Unsupported("seed values of an unknown version");
        if (Required(1) && TryReadName(objects, seed, "Filter") is string filter && !string.Equals(filter, options.Filter, StringComparison.Ordinal)) {
            throw Mismatch("the signature handler " + filter, nameof(PdfExternalSignatureOptions.Filter));
        }
        if (Required(2)) {
            IReadOnlyList<string> formats = ReadTextEntries(objects, seed, "SubFilter") ?? throw Unsupported("signature formats that cannot be read");
            if (formats.Count > 0 && !formats.Contains(ToSubFilterName(ResolveSignatureSubFilter(options)), StringComparer.Ordinal)) {
                throw Mismatch("the signature format " + string.Join(" or ", formats), nameof(PdfExternalSignatureOptions.SubFilter));
            }
        }
        if (Required(4)) {
            IReadOnlyList<string> reasons = ReadTextEntries(objects, seed, "Reasons") ?? throw Unsupported("signing reasons that cannot be read");
            // An empty list, or a single period, asks for a signature without a reason.
            bool noReason = reasons.Count == 0 || reasons.Count == 1 && reasons[0] == ".";
            if (noReason ? !string.IsNullOrWhiteSpace(options.Reason) : !reasons.Contains(options.Reason ?? string.Empty, StringComparer.Ordinal)) {
                throw Mismatch(noReason ? "a signature without a reason" : "one of these reasons: " + string.Join("; ", reasons), nameof(PdfExternalSignatureOptions.Reason));
            }
        }
        if (Required(5)) throw Unsupported("a legal attestation");
        if (Required(6) && !(HasEntry(objects, seed, "AddRevInfo") && ResolveObject(objects, seed.Items["AddRevInfo"]) is PdfBoolean { Value: false })) {
            throw Unsupported("revocation information inside the signature");
        }
        if (Required(8) && TryReadName(objects, seed, "LockDocument") is not ("false" or "auto")) throw Unsupported("the document to be locked after signing");
        if (Required(9)) throw Unsupported("a named signature appearance");
        if (HasRequiredFlags("Cert")) throw Unsupported("a particular signing certificate");
        if (HasRequiredFlags("TimeStamp")) throw Unsupported("a timestamp from a particular server");

        if (HasEntry(objects, seed, "MDP")) {
            PdfDictionary mdp = ResolveDictionary(objects, seed.Items["MDP"]) ?? throw Unsupported("a certification level that cannot be read");
            if (HasEntry(objects, mdp, "P")) {
                int level = ReadWholeNumber(objects, mdp, "P") is int value and >= 0 and <= 3 ? value : throw Unsupported("an unknown certification level");
                if (level == 0 ? profile != PdfSignatureProfile.Approval : profile != PdfSignatureProfile.Certification || (int)options.CertificationPermission != level) {
                    throw Mismatch(level == 0 ? "an approval signature" : "a certification signature with permission " + (PdfCertificationPermissionLevel)level,
                        nameof(PdfExternalSignatureOptions.Profile));
                }
            }
        }

        // External signers are handed a SHA-256 digest of the signed bytes.
        IReadOnlyList<string>? digests = ReadRequiredDigests(objects, seed);
        return digests is null || digests.Contains("SHA256", StringComparer.Ordinal)
            ? digests : throw Unsupported("the digest " + string.Join(" or ", digests));

        bool HasRequiredFlags(string key) => HasEntry(objects, seed, key) &&
            (ResolveDictionary(objects, seed.Items[key]) is not PdfDictionary entry ||
                HasEntry(objects, entry, "Ff") && ReadWholeNumber(objects, entry, "Ff") != 0);
        NotSupportedException Unsupported(string requirement) =>
            new("The signature field " + name + " requires " + requirement + ", which is not supported.");
        ArgumentException Mismatch(string requirement, string option) =>
            new("The signature field " + name + " requires " + requirement + ". Change " + option + " to match.", nameof(options));
    }

    private static int? ReadWholeNumber(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) =>
        dictionary.Items.TryGetValue(key, out PdfObject? value) && ResolveObject(objects, value) is PdfNumber number &&
        number.Value >= int.MinValue && number.Value <= int.MaxValue && Math.Truncate(number.Value) == number.Value ? (int)number.Value : null;

    /// <summary>Reads an array of names or text strings. Returns null when an item is something else.</summary>
    private static IReadOnlyList<string>? ReadTextEntries(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary, string key) {
        if (!HasEntry(objects, dictionary, key)) return Array.Empty<string>();
        if (ResolveObject(objects, dictionary.Items[key]) is not PdfArray array) return null;
        var values = new List<string>(array.Items.Count);
        foreach (PdfObject item in array.Items) {
            switch (ResolveObject(objects, item)) {
                case PdfName value: values.Add(value.Name); break;
                case PdfStringObj value: values.Add(value.Value); break;
                default: return null;
            }
        }
        return values;
    }

    /// <summary>Takes the page and rectangle of a signature appearance from the field that it fills.</summary>
    private static (int PageNumber, double Width, double Height) ReadSignatureWidgetPlace(Dictionary<int, PdfIndirectObject> objects,
        PdfReadDocument document, PdfDictionary widget, PdfReference reference, string name, PdfVisibleSignatureAppearanceOptions options) {
        if (!TryReadRect(widget, out double width, out double height) || width <= 0D || height <= 0D) {
            throw new ArgumentException("The signature field " + name + " is invisible, so it cannot show a signature appearance.", nameof(options));
        }
        for (int index = 0; index < document.Pages.Count; index++) {
            if (objects.TryGetValue(document.Pages[index].ObjectNumber, out PdfIndirectObject? page) && page.Value is PdfDictionary dictionary &&
                dictionary.Items.TryGetValue("Annots", out PdfObject? value) && ResolveObject(objects, value) is PdfArray annotations &&
                annotations.Items.Exists(item => item is PdfReference candidate && candidate.ObjectNumber == reference.ObjectNumber)) {
                return (index + 1, width, height);
            }
        }
        throw new InvalidOperationException("The signature field " + name + " is on no page of the document, so it cannot show a signature appearance.");
    }

    private static void AppendFieldLockReference(StringBuilder builder, SignatureFieldLock fieldLock,
        PdfStandardSecurityHandler? encryptionHandler, int objectNumber) {
        builder.Append("<< /Type /SigRef /TransformMethod /FieldMDP /Data ")
            .Append(fieldLock.Catalog.ObjectNumber.ToString(CultureInfo.InvariantCulture)).Append(' ')
            .Append(fieldLock.Catalog.Generation.ToString(CultureInfo.InvariantCulture))
            .Append(" R /TransformParams << /Type /TransformParams /Action /").Append(fieldLock.Action);
        if (fieldLock.Fields.Count > 0) {
            builder.Append(" /Fields [");
            foreach (string field in fieldLock.Fields) builder.Append(' ').Append(FormatSignatureText(field, encryptionHandler, objectNumber));
            builder.Append(" ]");
        }
        if (fieldLock.Permission is int permission) builder.Append(" /P ").Append(permission.ToString(CultureInfo.InvariantCulture));
        builder.Append(" /V /1.2 >> >>");
    }
}
