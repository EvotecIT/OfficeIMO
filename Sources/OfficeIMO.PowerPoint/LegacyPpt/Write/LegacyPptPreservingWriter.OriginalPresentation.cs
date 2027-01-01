using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        /// <summary>
        /// The presentation as it was loaded, read from its original file again when a changed text or table needs to be
        /// compared with what it was. Saves without such a change don't read it.
        /// </summary>
        private sealed class OriginalPresentation : IDisposable {
            private readonly LegacyPptPackage _package;
            private readonly LegacyPptProjectionMap _projectionMap;
            private readonly Dictionary<string, IReadOnlyDictionary<uint, PowerPointShape>> _shapes = new(StringComparer.Ordinal);
            private LegacyPptDocument? _source;
            private PowerPointDocument? _document;
            private LegacyPptPackageView? _view;
            private LegacyPptWriter.LegacyPptWriterPictureBulletCatalog? _pictureBullets;

            internal OriginalPresentation(LegacyPptPackage package, LegacyPptProjectionMap projectionMap) {
                _package = package;
                _projectionMap = projectionMap;
            }

            /// <summary>Gets the decoded binary presentation.</summary>
            internal LegacyPptDocument Source => _source ??= LegacyPptDocument.Load(_package.CopyOriginalBytes(),
                new LegacyPptImportOptions {
                    MaxInputBytes = int.MaxValue, MaxDecodedStorageBytes = long.MaxValue, Password = _package.EncryptionPassword
                });

            /// <summary>Gets the package the binary presentation was projected to.</summary>
            internal LegacyPptPackageView View {
                get {
                    if (_view != null) return _view;
                    _document = PowerPointDocument.ProjectLoadedLegacyPpt(Source, sourcePath: null, PowerPointFileFormat.Ppt,
                        new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly, MaxInputBytes = long.MaxValue });
                    return _view = LegacyPptPackageView.Open(_document.CapturePackageBytes());
                }
            }

            internal LegacyPptWriter.LegacyPptWriterPictureBulletCatalog PictureBullets {
                get {
                    if (_pictureBullets == null) {
                        LegacyPptWriter.TryReadPictureBulletCatalog(View, liveDocument: null, omitUnsupported: true,
                            out _pictureBullets, out _, _projectionMap.PictureBullets);
                    }
                    return _pictureBullets;
                }
            }

            /// <summary>Finds a shape of a slide or of a master, title master, notes master or handout master.</summary>
            internal PowerPointShape? FindShape(string partName, uint shapeId) {
                if (!_shapes.TryGetValue(partName, out IReadOnlyDictionary<uint, PowerPointShape>? shapes)) {
                    LegacyPptPackageView view = View;
                    PowerPointSlide? slide = _document!.Slides.FirstOrDefault(item =>
                        string.Equals(item.PartRef.Name, partName, StringComparison.Ordinal));
                    IEnumerable<PowerPointShape> found = LegacyPptWriter.FlattenShapeTreeForWrite(
                        slide?.Shapes ?? ReadMasterShapesForProjection(_document, view, partName), out _);
                    _shapes.Add(partName, shapes = found.Where(shape => shape.Id.HasValue).ToDictionary(shape => shape.Id!.Value));
                }
                return shapes.TryGetValue(shapeId, out PowerPointShape? result) ? result : null;
            }

            /// <summary>Finds the decoded table a slide's shape group held.</summary>
            internal LegacyPptShape? FindTable(uint slidePersistId, uint officeArtShapeId) =>
                FindTable(Source.Slides.FirstOrDefault(slide => slide.PersistId == slidePersistId)?.Shapes
                    ?? Array.Empty<LegacyPptShape>(), officeArtShapeId);

            private static LegacyPptShape? FindTable(IEnumerable<LegacyPptShape> shapes, uint officeArtShapeId) {
                foreach (LegacyPptShape shape in shapes) {
                    if (shape.Table != null && shape.ShapeId == officeArtShapeId) return shape;
                    if (shape.Table == null && FindTable(shape.Children, officeArtShapeId) is { } found) return found;
                }
                return null;
            }

            public void Dispose() {
                _view?.Dispose();
                _document?.Dispose();
            }
        }

        /// <summary>Compares a text box with its original and returns what changed about its text.</summary>
        private static bool TryCreateTextPatch(OriginalPresentation original, LegacyPptProjectedShape current,
            LegacyPptShapeProjection projection, LegacyPptWriter.LegacyPptWriterFontCatalog fonts,
            LegacyPptWriter.LegacyPptWriterPictureBulletCatalog pictureBullets, IReadOnlyList<LinkTarget>? links,
            out TextPatch? patch, out string? reason) {
            patch = null;
            if (!projection.CanEditTextFormatting) {
                reason = "its original text records are damaged or have no counterpart to change them with";
                return false;
            }
            if (original.FindShape(current.Part.Name, projection.OpenXmlShapeId) is not PowerPointTextBox textBox) {
                reason = "its original text could not be read again";
                return false;
            }
            OfficeXmlNode before = original.View.Resolve(current.Part.Name, textBox.XmlElement).Child(LegacyPptXml.P, "txBody");
            return TryCreateTextPatch(original, before, textBox, current.Element.Child(LegacyPptXml.P, "txBody"),
                (PowerPointTextBox)current.Shape, fonts, pictureBullets, links, out patch, out reason);
        }

        private static bool TryCreateTextPatch(OriginalPresentation original, OfficeXmlNode before, PowerPointTextBox? originalTextBox,
            OfficeXmlNode after, PowerPointTextBox? currentTextBox, LegacyPptWriter.LegacyPptWriterFontCatalog fonts,
            LegacyPptWriter.LegacyPptWriterPictureBulletCatalog pictureBullets, IReadOnlyList<LinkTarget>? links,
            out TextPatch? patch, out string? reason) {
            patch = null;
            string? problem = null;
            if (before.IsNone || after.IsNone
                || !LegacyPptWriter.TryBuildTextBodyContent(after, currentTextBox, fonts, pictureBullets,
                    out LegacyPptWriter.LegacyPptWriterTextBoxContent? current, out problem)) {
                reason = "its text formatting cannot be written (" + (problem ?? "it has no text").TrimEnd('.') + ")";
                return false;
            }
            if (!LegacyPptWriter.TryBuildTextBodyContent(before, originalTextBox, fonts, original.PictureBullets,
                    out LegacyPptWriter.LegacyPptWriterTextBoxContent? source, out problem)) {
                reason = "its original text formatting cannot be compared with the changed one (" + problem?.TrimEnd('.') + ")";
                return false;
            }
            patch = new TextPatch(source!, current!, links);
            reason = null;
            return true;
        }

        /// <summary>Pairs the links of a text with the original ones they still are, which keep their records.</summary>
        private static IReadOnlyList<LinkTarget> PairLinks(IReadOnlyList<LegacyPptTextInteraction> originals,
            LegacyPptWriter.LegacyPptWriterShapeInteractions current, PreservingInteractionContext context,
            LegacyPptWriter.LegacyPptWriterInteractionCatalog catalog, LegacyPptProjectionMap projectionMap) {
            LegacyPptWriter.LegacyPptWriterShapeInteractions remapped = context.Remap(current);
            var unused = originals.ToList();
            var links = new List<LinkTarget>(current.TextInteractions.Count);
            for (int index = 0; index < current.TextInteractions.Count; index++) {
                LegacyPptWriter.LegacyPptWriterTextInteraction link = current.TextInteractions[index];
                LegacyPptTextInteraction? original = unused.Where(item =>
                        InteractionsEqual(item.Interaction, link.Interaction, catalog, projectionMap))
                    .OrderBy(item => item.Start == link.Begin ? 0 : 1).FirstOrDefault();
                if (original != null) unused.Remove(original);
                links.Add(new LinkTarget(remapped.TextInteractions[index], original));
            }
            return links;
        }
    }
}
