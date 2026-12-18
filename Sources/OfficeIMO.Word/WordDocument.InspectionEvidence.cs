using OfficeIMO.ContentSafety;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Structural observations captured from the exact loader source bytes when requested; subsequent edits do not change this source report.</summary>
    public OfficePackageSecurityReport? SourcePackageSecurityReport { get; private set; }
    /// <summary>Identifies whether captured observations describe the original source, its decrypted package, or a reconstructed package.</summary>
    public string? SourcePackageSecurityScope { get; private set; }

    private static WordDocument WithSourcePackageInspection(WordDocument document, byte[]? sourceBytes, WordLoadOptions options,
        string scope = "source-container", OfficePackageSecurityReport? report = null) {
        try {
            if (options.LossPolicy == OfficeLossPolicy.Fail) document.CreateLoadReport(document.FilePath ?? "Word stream", TimeSpan.Zero).ThrowIfLoss();
            if (!options.CaptureSourcePackageSecurity) return document;
            document.SourcePackageSecurityReport = report ?? OfficePackageSecurityInspector.Inspect(
                sourceBytes ?? throw new ArgumentNullException(nameof(sourceBytes)), options.PackageSecurity);
            document.SourcePackageSecurityScope = scope;
            return document;
        } catch { document._persistenceMode = OfficeDocumentPersistenceMode.Explicit; document.Dispose(); throw; }
    }
    /// <summary>Inspects the currently loaded document without reopening, saving, or executing its content. Source-load limits remain the caller's responsibility.</summary>
    public OfficeContentSafetyReport InspectLoadedContentSafety(OfficeContentSafetyOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        WordPartView main = WordPackageView.For(this).Main
            ?? throw new InvalidDataException("The package has no Word main document part.");
        return InspectContentSafetyDocument(main.RootNamed(WordXml.W, "document"), ReadRelatedRoots,
            options, targets: null, cancellationToken);

        IEnumerable<OfficeXmlNode> ReadRelatedRoots(string type, string rootName) {
            foreach (WordPartView part in main.Parts(type)) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode root = part.RootNamed(WordXml.W, rootName);
                if (root.Exists) yield return root;
            }
        }
    }
}
