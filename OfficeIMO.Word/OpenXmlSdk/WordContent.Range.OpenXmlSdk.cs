using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;

namespace OfficeIMO.Word {
    // SDK entry points of ranges, hyperlinks, field inventory, the format catalog and drawing layout, kept for callers
    // that still hold SDK elements. Each forwards to the OfficeXmlNode implementation.

    public sealed partial class WordRange {
        internal WordRange(WordDocument document, Paragraph startParagraph, int start, Paragraph endParagraph, int end,
            BookmarkStart? anchor = null, IReadOnlyDictionary<OfficeXmlNode, int>? fieldDepths = null)
            : this(document, OfficeXmlNode.FromSdk(startParagraph), start, OfficeXmlNode.FromSdk(endParagraph), end,
                OfficeXmlNode.FromSdk(anchor), fieldDepths) { }

        internal static List<Paragraph>? GetParagraphsBetween(Paragraph start, Paragraph end) =>
            GetParagraphsBetween(OfficeXmlNode.FromSdk(start), OfficeXmlNode.FromSdk(end))?.ConvertAll(paragraph => (Paragraph)paragraph.SdkElement!);

        // WordBookmark reads the SDK package, so a range edited on the owned layer opens it here.
        private WordBookmark CreateBookmark(OfficeXmlNode paragraph, OfficeXmlNode start) {
            _document.OpenSdkPackage(null);
            Resolve();
            return new WordBookmark(_document, (Paragraph)_document.ReadRetainedNode(paragraph).SdkElement!,
                (BookmarkStart)_document.ReadRetainedNode(start).SdkElement!);
        }
    }

    public partial class WordHyperLink {
        internal Hyperlink _hyperlink => (Hyperlink)ElementNode.SdkElement!;
        internal Run? _run => RunNode.SdkElement as Run;
        internal RunProperties? _runProperties => PropertiesNode.SdkElement as RunProperties;

        /// <summary>Wraps a hyperlink from a package already held by the SDK.</summary>
        internal WordHyperLink(WordDocument document, Paragraph paragraph, Hyperlink hyperlink, Run? activeRun = null)
            : this(document, OfficeXmlNode.FromSdk(paragraph), OfficeXmlNode.FromSdk(hyperlink), OfficeXmlNode.FromSdk(activeRun)) { }

        // Relationship ids are unique within their owner, which indexes them, so a lookup doesn't
        // walk every hyperlink relationship of the part as searching HyperlinkRelationships does.
        internal static HyperlinkRelationship? FindHyperlinkRelationship(OpenXmlPartContainer? owner, string? id) {
            if (owner == null || string.IsNullOrEmpty(id)) return null;
            try {
                return owner.GetReferenceRelationship(id!) as HyperlinkRelationship;
            } catch (KeyNotFoundException) {
                return null;
            }
        }

        private static void DeleteSdkHyperlinkRelationship(object part, string? id) {
            var owner = (OpenXmlPart)part;
            if (FindHyperlinkRelationship(owner, id) is { } relationship) owner.DeleteReferenceRelationship(relationship);
        }

        internal static OpenXmlPart? ResolveRelationshipPart(WordDocument document, OpenXmlElement paragraph) {
            OpenXmlElement? parent = paragraph.Parent;
            while (parent != null && parent is not Body && parent is not Header && parent is not Footer && parent is not Footnote && parent is not Endnote && parent is not Comment) {
                parent = parent.Parent;
            }

            if ((parent as Header)?.HeaderPart is { } headerPart) return headerPart;
            if ((parent as Footer)?.FooterPart is { } footerPart) return footerPart;

            MainDocumentPart? mainPart = document._wordprocessingDocument?.MainDocumentPart;
            if (parent is Footnote) return mainPart?.FootnotesPart;
            if (parent is Endnote) return mainPart?.EndnotesPart;
            if (parent is Comment) return mainPart?.WordprocessingCommentsPart;
            return mainPart;
        }
    }

    internal static partial class WordFieldInventory {
        // Existing SDK consumers, including PDF field diagnostics, keep their original element identity.
        internal static IReadOnlyList<FieldInfoCandidate> InspectWithSource(WordDocument document) =>
            InspectStories(WordPackageView.ForSdkPackage(document._wordprocessingDocument).Main is { } main
                ? EnumerateFieldRoots(main) : Enumerable.Empty<NodeFieldRoot>());

        internal static OfficeXmlNode BodyNode(WordDocument document) =>
            document._ownedModel is { } model
                ? new OfficeXmlNode(model.Document, model.Body)
                : OfficeXmlNode.FromSdk(document.TryGetBodyRoot());

        internal static IEnumerable<FieldRoot> EnumerateFieldRoots(MainDocumentPart mainPart) {
            WordPartView? main = WordPackageView.ForSdkPackage(mainPart.OpenXmlPackage).Main;
            if (main == null) yield break;
            foreach (NodeFieldRoot root in EnumerateFieldRoots(main)) {
                yield return new FieldRoot((OpenXmlCompositeElement)root.Root.SdkElement!, root.LocationKind, root.PartUri);
            }
        }

        internal sealed class FieldRoot {
            internal FieldRoot(OpenXmlCompositeElement root, WordFieldLocationKind locationKind, string partUri) {
                Root = root;
                LocationKind = locationKind;
                PartUri = partUri;
            }

            internal OpenXmlCompositeElement Root { get; }

            internal WordFieldLocationKind LocationKind { get; }

            internal string PartUri { get; }
        }

        internal sealed partial class FieldInfoCandidate {
            internal OpenXmlElement SourceElement => (OpenXmlElement)_source.SdkElement!;
        }
    }

    internal static partial class WordFormatCatalog {
        internal static OfficeFormatDescriptor GetDescriptor(WordprocessingDocumentType documentType) => documentType switch {
            WordprocessingDocumentType.MacroEnabledDocument => Formats[3],
            WordprocessingDocumentType.Template => Formats[4],
            WordprocessingDocumentType.MacroEnabledTemplate => Formats[5],
            _ => Formats[2]
        };
    }

    internal static partial class WordDrawingLayoutReader {
        internal static bool TryRead(WordDrawing? drawing, out WordDrawingLayoutInfo snapshot) =>
            TryRead(OfficeXmlNode.FromSdk(drawing), out snapshot);

        internal static void SetExtent(WordDrawing drawing, long? widthEmu, long? heightEmu) =>
            SetExtent(OfficeXmlNode.FromSdk(drawing), widthEmu, heightEmu);
    }
}
