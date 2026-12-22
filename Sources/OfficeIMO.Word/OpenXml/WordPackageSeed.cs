using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// One of Word's default packages, read once. <see cref="WordPackageModel.Open(WordPackageSeed)"/> gives every new document
/// its own copy of the parts it uses, so nothing a document edits is shared.
/// </summary>
internal sealed class WordPackageSeed {
    // The parts that creating, editing or saving an ordinary document reads.
    private static readonly HashSet<string> ParsedParts = new(StringComparer.Ordinal) {
        OfficeOpcEditablePackage.ContentTypesPartName, "/_rels/.rels", "/word/_rels/document.xml.rels",
        WordDefaultPackage.Main, WordDefaultPackage.Styles, "/word/settings.xml", "/word/footnotes.xml", "/word/endnotes.xml"
    };
    private readonly Lazy<OfficeOpcPackageTemplate> _package;

    /// <summary>Keeps <paramref name="bytes"/>, a package <see cref="WordDefaultPackage"/> built, which must not change.</summary>
    internal WordPackageSeed(byte[] bytes) {
        Bytes = bytes;
        _package = new Lazy<OfficeOpcPackageTemplate>(() => new OfficeOpcPackageTemplate(bytes, ParsedParts.Contains));
    }

    internal byte[] Bytes { get; }

    internal OfficeOpcPackageTemplate Package => _package.Value;
}
