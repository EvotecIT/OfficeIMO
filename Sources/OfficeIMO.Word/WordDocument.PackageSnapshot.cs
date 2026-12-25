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
    internal byte[] CurrentPackageBytes() => Model.ToBytes();

    /// <summary>
    /// A writable copy of the document as it stands, carrying the in-memory table, table-of-contents and property state a
    /// save reads, so saving the copy leaves this document untouched. Fields added for a document property show its value,
    /// as they do in a saved file.
    /// </summary>
    internal WordDocument CreateWritableSnapshot() {
        WordDocument copy = CreateWritableSnapshot(preserveGeneratedToc: true);
        CopySourceStateTo(copy);
        return copy;
    }

    /// <summary>
    /// What the document knows about the file it was loaded from: its format, what importing it lost and its captured
    /// security report. The package itself doesn't hold any of this.
    /// </summary>
    private void CopySourceStateTo(WordDocument copy) {
        copy.SourceFormat = SourceFormat;
        copy.IsWord69Source = IsWord69Source;
        copy._legacyDocImportDiagnostics = _legacyDocImportDiagnostics;
        copy._legacyDocUnsupportedFeatures = _legacyDocUnsupportedFeatures;
        copy._legacyDocPreservedFeatures = _legacyDocPreservedFeatures;
        copy._legacyDocCompoundFeatures = _legacyDocCompoundFeatures;
        copy._legacyDocSourceCompoundFile = _legacyDocSourceCompoundFile;
        copy._legacyDocSourcePath = _legacyDocSourcePath;
        copy._openXmlOriginalPackageBytes = _openXmlOriginalPackageBytes;
        copy._legacyWordProcessorDiagnostics = _legacyWordProcessorDiagnostics;
        copy._xmlSourceDiagnostics = _xmlSourceDiagnostics;
        copy._xmlSourcePath = _xmlSourcePath;
        copy._xmlSourceStream = _xmlSourceStream;
        copy._flatOpcMainContentType = _flatOpcMainContentType;
        copy.SourcePackageSecurityReport = SourcePackageSecurityReport;
        copy.SourcePackageSecurityScope = SourcePackageSecurityScope;
    }

    /// <summary>
    /// The copy without the source state, for a new document that is saved: losses of the target's import would
    /// refuse that save.
    /// </summary>
    internal WordDocument CreateWritableSnapshot(bool preserveGeneratedToc) {
        byte[] bytes = Model.ToBytes();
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
        CopyPropertyFieldsTo(copy);
        return copy;
    }

    /// <summary>
    /// A copy for an export that reads the document directly, or null when the document already shows what a saved file
    /// would show in the fields added for a document property.
    /// </summary>
    internal WordDocument? CreateSnapshotWithPropertyFields() {
        if (!HasOutdatedPropertyFields) return null;
        WordDocument copy = CreateWritableSnapshot();
        copy.FilePath = FilePath;
        return copy;
    }
}
