using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>The document's package, or <see cref="ObjectDisposedException"/> once the document is disposed.</summary>
    internal WordPackageModel Model => _ownedModel ?? throw new ObjectDisposedException(nameof(WordDocument));

    /// <summary>The limit on characters in one part, or zero for none.</summary>
    internal long PackageMaxCharactersInPart => Model.MaximumCharactersInPart;

    /// <summary>
    /// The package as it stands, written out without the save pipeline: no field updates, metadata stamping or
    /// save-time checks, and the document itself is left as it is.
    /// </summary>
    internal byte[] CurrentPackageBytes() => OwnedPackageBytes(Model);

    private static byte[] OwnedPackageBytes(WordPackageModel model) {
        if (!model.IsChanged) return model.SourceBytes;
        using var buffer = new MemoryStream(model.SaveCapacity);
        model.Save(buffer);
        return buffer.ToArray();
    }

    /// <summary>
    /// A writable copy of the document as it stands, carrying the in-memory table and table-of-contents state a save
    /// reads, so saving the copy leaves this document untouched.
    /// </summary>
    internal WordDocument CreateWritableSnapshot() => CreateWritableSnapshot(preserveGeneratedToc: true);

    internal WordDocument CreateWritableSnapshot(bool preserveGeneratedToc) {
        byte[] bytes = OwnedPackageBytes(Model);
        // The copy may keep reading the stream it was loaded from, so it stays open with the copy.
        var ownedSnapshot = new MemoryStream(bytes, writable: false);
        // The copy keeps the source's XML limits, so a part edited past them fails here.
        WordDocument copy = LoadFromStream(ownedSnapshot, new WordLoadOptions {
            MaxInputBytes = Math.Max(WordLoadOptions.DefaultMaxInputBytes, bytes.LongLength),
            PackageOptions = _loadState?.PackageOptions
        }, captureSourcePackageSecurity: false, detectXml: false);
        WordTable.CopyPackageGridNormalizationState(WordPackageView.For(this), WordPackageView.For(copy));
        copy._tableNormalizationRequired = TableNormalizationRequired;
        if (preserveGeneratedToc) copy._generatedTableOfContent = _generatedTableOfContent?.CopyToOwnedSnapshot(copy);
        _bibliography?.WriteSnapshot(copy);
        return copy;
    }
}
