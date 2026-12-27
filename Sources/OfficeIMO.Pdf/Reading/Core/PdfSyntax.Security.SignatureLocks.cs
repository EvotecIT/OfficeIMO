namespace OfficeIMO.Pdf;

internal static partial class PdfSyntax {
    /// <summary>
    /// Finds the signature fields of one file and their full names, which include the names of the fields above them.
    /// </summary>
    private sealed class SignatureFieldNameReader {
        // The names repeat those of the fields above, so together they can be far longer than the file.
        private const int MaximumNameCharacters = 16 * 1024 * 1024;
        private readonly Dictionary<int, PdfIndirectObject> _objects;
        private readonly int _maximumDepth;
        private readonly CancellationToken _cancellationToken;
        private readonly List<string> _names = new();
        private int _remainingCharacters = MaximumNameCharacters;

        internal SignatureFieldNameReader(Dictionary<int, PdfIndirectObject> objects, PdfReadLimits limits, CancellationToken cancellationToken) {
            _objects = objects;
            _maximumDepth = limits.MaxFormFieldDepth;
            _cancellationToken = cancellationToken;
        }

        /// <summary>
        /// Whether the dictionary is a signature field, by its own type or, when it holds a value, by the type of a field above it.
        /// A field that is nested too deeply has no name.
        /// </summary>
        internal bool TryRead(PdfDictionary dictionary, out string? fieldName) {
            fieldName = null;
            string? type = TryReadName(_objects, dictionary, "FT");
            if (type is null ? !dictionary.Items.ContainsKey("Parent") || !dictionary.Items.TryGetValue("V", out PdfObject? value) || value is not PdfReference
                : type != "Sig") return false;

            _names.Clear();
            long length = 0;
            PdfDictionary? field = dictionary;
            for (int depth = 0; field is not null && depth < _maximumDepth; depth++) {
                _cancellationToken.ThrowIfCancellationRequested();
                type ??= TryReadName(_objects, field, "FT");
                if (TryReadText(_objects, field, "T") is string name) {
                    _names.Add(name);
                    length += name.Length + 1L;
                }
                field = field.Items.TryGetValue("Parent", out PdfObject? parent) ? ResolveObject(_objects, parent) as PdfDictionary : null;
            }
            if (type != "Sig") return false;
            if (field is null && _names.Count > 0 && length <= _remainingCharacters) {
                _remainingCharacters -= (int)length;
                _names.Reverse();
                fieldName = string.Join(".", _names);
            }
            return true;
        }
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
