using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using SdkElement = DocumentFormat.OpenXml.OpenXmlElement;
using SdkMiscNode = DocumentFormat.OpenXml.OpenXmlMiscNode;

namespace OfficeIMO.Word {
    /// <summary>
    /// The one place where a document held by OfficeIMO's own Open XML layer meets the Open XML SDK. Its contract with
    /// the engine takes package bytes and owned tree positions, never SDK types: the engine hands over the document as
    /// it stands, the bridge opens the SDK package over those bytes, and the SDK package is the document from then on.
    /// It is written to move into an opt-in package later, with the SDK dependency.
    /// </summary>
    internal static class WordOpenXmlSdkBridge {
        /// <summary>Opens the SDK package for <paramref name="document"/> over <paramref name="packageBytes"/>.</summary>
        internal static void OpenPackage(WordDocument document, byte[] packageBytes, WordSdkDeferredLoad load) =>
            document.AttachSdkPackage(packageBytes, load);

        /// <summary>
        /// Pairs every element of the owned main document tree with the SDK element built from it, by walking both trees
        /// together right after the SDK package opens, before anything edits it. Paragraph objects handed out earlier
        /// then find their elements whatever later edits move. Both trees hold the same markup; text between elements,
        /// comments and processing instructions are skipped on both sides.
        /// </summary>
        internal static object?[] MapOwnedTree(OfficeXmlTree tree, SdkElement sdkRoot) {
            var map = new object?[tree.NodeCount];
            var pending = new Stack<(int Node, SdkElement Element)>();
            pending.Push((tree.Root, sdkRoot));
            while (pending.Count > 0) {
                (int node, SdkElement element) = pending.Pop();
                map[node] = element;
                int sibling = NextOwnedElement(tree, tree.NextSiblingOf(node));
                if (sibling != OfficeXmlTree.NoNode && NextElement(element.NextSibling()) is { } sdkSibling)
                    pending.Push((sibling, sdkSibling));

                int child = NextOwnedElement(tree, tree.FirstChildOf(node));
                if (child != OfficeXmlTree.NoNode && NextElement(element.FirstChild) is { } sdkChild)
                    pending.Push((child, sdkChild));
            }
            WordTable.BindOwnedGridNormalizationState(tree, map);
            return map;
        }

        private static int NextOwnedElement(OfficeXmlTree tree, int node) {
            while (node != OfficeXmlTree.NoNode && tree.KindOf(node) != OfficeXmlTreeNodeKind.Element)
                node = tree.NextSiblingOf(node);
            return node;
        }

        private static SdkElement? NextElement(SdkElement? element) {
            while (element is SdkMiscNode) element = element.NextSibling();
            return element;
        }
    }

    public partial class WordDocument {
        /// <summary>
        /// Opens the SDK package over the bytes of a document that was loaded without it, with the load's settings,
        /// and builds the document model on it as a load through the SDK would have.
        /// </summary>
        internal void AttachSdkPackage(byte[] packageBytes, WordSdkDeferredLoad load) {
            OpenSettings settings = CreateOpenSettings(load.OpenSettings);
            Stream packageStream = CreateLegacyValidationPackageStream(packageBytes, load.ReadOnly, int.MaxValue);
            try {
                WordZipPackage? zipPackage = null;
                WordprocessingDocument wordDocument = load.ReadOnly
                    ? OfficeIMO.OpenXml.Internal.OfficeOpenXmlReadOnlyPackage.OpenWordprocessing(packageStream, settings)
                    : OpenOwnedEditablePackage(packageStream, settings, out zipPackage);
                _ownedPackageStream = packageStream;
                _legacyValidationEncodedPackageBytes = CaptureLegacyValidationEncodedPackage(packageBytes, load.ReadOnly);
                _ownedZipPackage = zipPackage;
                _wordprocessingDocument = wordDocument;
                _document = wordDocument.MainDocumentPart?.Document ?? throw new InvalidOperationException("Document is missing.");
                if (load.Created) {
                    // As CreateInternal sets up a document over the default package; the identifier state is still the
                    // fresh one it would reset. The cached style catalog applies only while the copied part is unedited.
                    InitializeNewDocumentFacade(this);
                    _defaultPackageThemePart = wordDocument.MainDocumentPart?.ThemePart;
                    _defaultPackageStylesPart = wordDocument.MainDocumentPart?.StyleDefinitionsPart;
                    _defaultPackageType = wordDocument.DocumentType;
                } else {
                    LoadDocument();
                    WordChart.InitializeAxisIdSeed(wordDocument);
                }
            } catch {
                packageStream.Dispose();
                _ownedPackageStream = null;
                _legacyValidationEncodedPackageBytes = null;
                _ownedZipPackage = null;
                _wordprocessingDocumentValue = null;
                _documentValue = null;
                _defaultPackageThemePart = null;
                _defaultPackageStylesPart = null;
                _sections.Clear();
                throw;
            }
        }
    }
}
