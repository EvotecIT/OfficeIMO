using System.Security.Cryptography;

namespace OfficeIMO.Pdf;

/// <summary>Retains authenticated Standard security while protecting a normalized mutation output.</summary>
internal sealed class PdfSourceEncryptionContext {
    private readonly PdfStandardSecurityHandler _handler;
    private readonly PdfDictionary _dictionary;
    private readonly byte[] _permanentId;
    private readonly PdfLoadOptions _readOptions;

    internal PdfLoadOptions ReadOptions => _readOptions;

    private PdfSourceEncryptionContext(PdfStandardSecurityHandler handler, PdfDictionary dictionary,
        byte[] permanentId, PdfLoadOptions readOptions) {
        _handler = handler;
        _dictionary = dictionary;
        _permanentId = permanentId;
        _readOptions = readOptions;
    }

    internal static PdfSourceEncryptionContext? Create(PdfReadDocument document, CancellationToken cancellationToken = default) =>
        Create(document.Objects, document.TrailerRaw, document.Security, document.ReadOptions, cancellationToken);

    internal static PdfSourceEncryptionContext? Create(Dictionary<int, PdfIndirectObject> objects, string trailerRaw,
        PdfDocumentSecurityInfo security, PdfLoadOptions? readOptions, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!security.HasEncryption) return null;
        PdfLoadOptions options = PdfLoadOptions.Resolve(readOptions);
        if (!PdfSyntax.TryCreateDecryptor(objects, trailerRaw, options, out PdfStandardSecurityHandler? handler, cancellationToken) || handler is null) {
            throw new PdfUnsupportedEncryptionException("The authenticated source encryption context could not be retained.");
        }
        PdfReference reference = PdfSyntax.ReadTrailerReference(trailerRaw, "Encrypt", options.Limits, cancellationToken)
            ?? throw new PdfUnsupportedEncryptionException("The source encryption dictionary reference is missing.");
        PdfDictionary dictionary = PdfObjectLookup.TryGet(objects, reference, out PdfIndirectObject? indirect)
            ? indirect.Value as PdfDictionary ?? throw new PdfUnsupportedEncryptionException("The source encryption dictionary is unreadable.")
            : throw new PdfUnsupportedEncryptionException("The source encryption dictionary is missing.");
        EnsureDirectEncryptionDictionary(dictionary, cancellationToken);
        byte[] permanentId = PdfSyntax.ReadPermanentTrailerIdentifier(trailerRaw)
            ?? throw new PdfUnsupportedEncryptionException("The permanent file identifier required to retain encryption is missing.");
        return new PdfSourceEncryptionContext(handler, dictionary, permanentId, options);
    }

    /// <summary>Encrypts a complete generated PDF, allowing read budgets for its generated structure.</summary>
    internal byte[] ProtectGenerated(byte[] plaintext, long? maximumOutputBytes, CancellationToken cancellationToken = default) {
        PdfStructuralMarkerCounts generated = PdfSyntax.InspectStructuralMarkers(plaintext, _readOptions.Limits);
        var growth = new PdfGeneratedOutputGrowth(
            minimumRawStreamBytes: generated.MaximumRawStreamBytes,
            minimumDecodedStreamBytes: generated.ObjectStreamMembers > 0 ? PdfObjectStreamPack.DecodedBytesAllowance : 0,
            minimumObjectCharacters: generated.MaximumObjectCharacters,
            minimumTokensPerObject: generated.MaximumObjectCharacters);
        return Protect(plaintext, maximumOutputBytes,
            generatedReadOptions: PdfLoadOptions.WithGeneratedOutputGrowth(_readOptions, (int)Math.Min(int.MaxValue, (long)generated.IndirectObjectHeaders + generated.ObjectStreamMembers), growth),
            cancellationToken: cancellationToken);
    }

    /// <summary>Encrypts final object numbers without changing page/object mapping or password entries.</summary>
    internal byte[] Protect(byte[] plaintext, long? maximumOutputBytes = null, PdfLoadOptions? generatedReadOptions = null,
        CancellationToken cancellationToken = default) =>
        Protect(plaintext, out _, maximumOutputBytes, generatedReadOptions, cancellationToken);

    internal byte[] Protect(byte[] plaintext, out PdfGeneratedOutputGrowth growth, long? maximumOutputBytes = null,
        PdfLoadOptions? generatedReadOptions = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions options = PdfLoadOptions.WithMinimumInputBytes(generatedReadOptions ?? _readOptions, plaintext.LongLength);
        var (objects, trailerRaw) = PdfSyntax.ParseObjects(plaintext, options, out _, out _, cancellationToken);
        int root = PdfSyntax.ReadTrailerReference(trailerRaw, "Root", options.Limits, cancellationToken)?.ObjectNumber
            ?? throw new InvalidDataException("The mutation output does not contain a root reference.");
        int info = PdfSyntax.ReadTrailerReference(trailerRaw, "Info", options.Limits, cancellationToken)?.ObjectNumber ?? 0;
        // Object streams are packed again here, because encryption applies to the stream and not to its members.
        PdfFileForm form = PdfRewriteFileForm.Read(objects);
        PdfRewriteFileForm.RemoveFileStructure(objects);
        if (form == PdfFileForm.ObjectStreams && !_handler.ProtectsObjectStreams) form = PdfFileForm.CrossReferenceStream;
        int maximumObjectNumber = objects.Keys.Max();
        // Mutation assemblers produce contiguous, generation-zero objects. Preserve their mapping.
        if (objects.Count != maximumObjectNumber || objects.Values.Any(static item => item.Generation != 0)) {
            throw new NotSupportedException("Retaining encryption requires a normalized mutation output.");
        }
        var identityMap = objects.Keys.ToDictionary(static number => number, static number => number);
        var context = new PdfPageExtractor.SerializationContext(identityMap, 0,
            new Dictionary<int, Dictionary<string, PdfObject>>(), objects, preserveRawStringBytes: true,
            cancellationToken: cancellationToken);
        var encrypted = new List<PdfSerializedObject>(objects.Count + 1);
        int maximumCiphertextStreamBytes = 0;
        for (int number = 1; number <= maximumObjectNumber; number++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfObject value = objects[number].Value;
            bool packed = form == PdfFileForm.ObjectStreams && number != root && value is not PdfStream;
            encrypted.Add(packed ? PdfPageExtractor.SerializeIndirectObjectForAssembly(number, value, context) : Encrypt(number, value));
        }
        if (form == PdfFileForm.ObjectStreams) {
            encrypted = PdfFileAssembler.PackObjects(encrypted, root,
                (number, pack) => Encrypt(number, pack.TakeStream(cancellationToken)), cancellationToken);
        }
        int encryptionNumber = encrypted.Count + 1;
        encrypted.Add(PdfPageExtractor.SerializeIndirectObjectForAssembly(encryptionNumber, _dictionary, context));
        byte[] digest;
#if NET8_0_OR_GREATER
        digest = SHA256.HashData(plaintext);
#else
        using (SHA256 hash = SHA256.Create()) digest = hash.ComputeHash(plaintext);
#endif
        string trailer = " /Encrypt " + PdfSyntaxEscaper.IndirectReference(encryptionNumber) +
            " /ID [" + PdfSyntaxEscaper.HexString(_permanentId, cancellationToken) + " " + PdfSyntaxEscaper.HexString(digest.Take(16).ToArray(), cancellationToken) + "]";
        using var output = new MemoryStream();
        using var bounded = new PdfBoundedWriteStream(output, maximumOutputBytes,
            "The encrypted mutation output exceeds the configured output limit.");
        PdfFileAssembler.Assemble(bounded, encrypted, root, info,
            PdfFileAssembler.ParseHeaderVersionOrDefault(PdfSyntax.GetHeaderVersion(plaintext)), trailer,
            // The members are packed already, and the encryption dictionary must stay outside object streams.
            form == PdfFileForm.ClassicTable ? form : PdfFileForm.CrossReferenceStream, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        growth = new PdfGeneratedOutputGrowth(minimumRawStreamBytes: maximumCiphertextStreamBytes);
        return output.ToArray();

        PdfSerializedObject Encrypt(int number, PdfObject plain) {
            PdfObject value = _handler.EncryptObject(number, 0, plain, cancellationToken);
            if (value is PdfStream encryptedStream) {
                maximumCiphertextStreamBytes = Math.Max(maximumCiphertextStreamBytes, encryptedStream.Data.Length);
            }
            return PdfPageExtractor.SerializeIndirectObjectForAssembly(number, value, context);
        }
    }

    private static void EnsureDirectEncryptionDictionary(PdfObject value, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (value is PdfReference) throw new PdfUnsupportedEncryptionException("Retaining an encryption dictionary with indirect entries is not supported.");
        if (value is PdfDictionary dictionary) {
            foreach (PdfObject child in dictionary.Items.Values) EnsureDirectEncryptionDictionary(child, cancellationToken);
        } else if (value is PdfArray array) {
            foreach (PdfObject child in array.Items) EnsureDirectEncryptionDictionary(child, cancellationToken);
        }
    }
}
