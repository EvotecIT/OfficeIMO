namespace OfficeIMO.Word.OpenXml;

internal sealed partial class WordPackageView {
    // Stream unchanged parts so an extraction budget can reject oversized images before allocating them.
    internal Stream OpenPartContent(WordPartView part, CancellationToken cancellationToken) =>
        _owned != null ? _owned.OpenPartContentStream(part.PartName, cancellationToken) : part.OpenRead();
}
