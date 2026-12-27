namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    /// <summary>
    /// Whether the dictionary is a signature field, by its own type or, when it holds a value, by the type of the field above it.
    /// The name includes the names of the fields above it, as form fields are named everywhere else.
    /// </summary>
    private static bool TryReadSignatureField(Dictionary<int, PdfIndirectObject> objects, PdfDictionary dictionary,
        out string? fieldName, CancellationToken cancellationToken) {
        fieldName = null;
        string? type = TryReadName(objects, dictionary, "FT");
        if (type is null ? !dictionary.Items.ContainsKey("Parent") || !dictionary.Items.TryGetValue("V", out PdfObject? value) || value is not PdfReference
            : type != "Sig") return false;

        var visited = new HashSet<PdfDictionary>();
        for (PdfDictionary? field = dictionary; field is not null && visited.Add(field);
            field = field.Items.TryGetValue("Parent", out PdfObject? parent) ? ResolveObject(objects, parent) as PdfDictionary : null) {
            cancellationToken.ThrowIfCancellationRequested();
            type ??= TryReadName(objects, field, "FT");
            if (TryReadText(objects, field, "T") is string name) fieldName = fieldName is null ? name : name + "." + fieldName;
        }
        return type == "Sig";
    }

    private static PdfSignatureFieldLockInfo? ReadSignatureFieldLockInfo(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary signatureField,
        CancellationToken cancellationToken) {
        if (!signatureField.Items.TryGetValue("Lock", out PdfObject? lockObject) ||
            ResolveObject(objects, lockObject) is not PdfDictionary lockDictionary) {
            return null;
        }

        return ReadFieldLockTransformParameters(objects, lockDictionary, cancellationToken);
    }

    private static PdfSignatureFieldLockInfo? ReadSignatureFieldMdpInfo(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary signature,
        CancellationToken cancellationToken) {
        if (!signature.Items.TryGetValue("Reference", out PdfObject? referenceObject)) {
            return null;
        }

        if (ResolveObject(objects, referenceObject) is not PdfArray references) {
            return CreateFailClosedFieldLock();
        }

        PdfSignatureFieldLockInfo? fieldLock = null;
        for (int i = 0; i < references.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (ResolveObject(objects, references.Items[i]) is not PdfDictionary reference) {
                return CreateFailClosedFieldLock();
            }

            string? transformMethod = TryReadName(objects, reference, "TransformMethod");
            if (string.IsNullOrEmpty(transformMethod)) {
                return CreateFailClosedFieldLock();
            }

            if (!string.Equals(transformMethod, "FieldMDP", StringComparison.Ordinal)) {
                continue;
            }

            if (fieldLock is not null ||
                !reference.Items.TryGetValue("TransformParams", out PdfObject? transformParamsObject) ||
                ResolveObject(objects, transformParamsObject) is not PdfDictionary transformParams) {
                return CreateFailClosedFieldLock();
            }

            fieldLock = ReadFieldLockTransformParameters(objects, transformParams, cancellationToken);
        }

        return fieldLock;
    }

    private static PdfSignatureFieldLockInfo ReadFieldLockTransformParameters(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary transformParameters,
        CancellationToken cancellationToken) {
        string? action = TryReadName(objects, transformParameters, "Action");
        if (!string.Equals(action, "All", StringComparison.Ordinal) &&
            !string.Equals(action, "Include", StringComparison.Ordinal) &&
            !string.Equals(action, "Exclude", StringComparison.Ordinal)) {
            return CreateFailClosedFieldLock();
        }

        IReadOnlyList<string> fields = Array.Empty<string>();
        if (!string.Equals(action, "All", StringComparison.Ordinal) &&
            !TryReadFieldLockNames(objects, transformParameters, out fields, cancellationToken)) {
            return CreateFailClosedFieldLock();
        }

        int? permission = transformParameters.Items.TryGetValue("P", out PdfObject? permissionObject) &&
            ResolveObject(objects, permissionObject) is PdfNumber { Value: 1D or 2D or 3D } number ? (int)number.Value : null;
        return new PdfSignatureFieldLockInfo(action, fields, permission);
    }

    private static bool TryReadFieldLockNames(
        Dictionary<int, PdfIndirectObject> objects,
        PdfDictionary transformParameters,
        out IReadOnlyList<string> fields,
        CancellationToken cancellationToken) {
        fields = Array.Empty<string>();
        if (!transformParameters.Items.TryGetValue("Fields", out PdfObject? fieldsObject) ||
            ResolveObject(objects, fieldsObject) is not PdfArray fieldsArray ||
            fieldsArray.Items.Count == 0) {
            return false;
        }

        var values = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < fieldsArray.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            string? field = ReadNameOrText(objects, fieldsArray.Items[i]);
            if (string.IsNullOrEmpty(field)) {
                return false;
            }

            if (seen.Add(field!)) {
                values.Add(field!);
            }
        }

        fields = values.AsReadOnly();
        return true;
    }

    private static PdfSignatureFieldLockInfo CreateFailClosedFieldLock() =>
        new("All", Array.Empty<string>());
}
