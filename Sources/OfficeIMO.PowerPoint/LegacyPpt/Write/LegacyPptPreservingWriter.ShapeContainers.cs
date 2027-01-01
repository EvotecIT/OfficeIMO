using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private static bool TryRewriteShapeContainer(
            LegacyPptRecord shapeContainer, ProjectedShapeEdit edit,
            bool anchorUsesEmus, out byte[] bytes) {
            // Numbering and picture bullets of outline text are in the document, those of other text with the shape.
            bool rewriteStyle9 = edit.TextPatch?.ChangesExtendedStyle == true;
            if (rewriteStyle9 && shapeContainer.Children.Count(
                    child => child.Type == OfficeArtClientData) > 1) {
                bytes = shapeContainer.CopyRecordBytes();
                return false;
            }
            var children = new List<byte[]>(shapeContainer.Children.Count + 1);
            bool patchedAnchor = !edit.Bounds.HasValue;
            bool rewritePrimaryFopt = edit.ShapeTransform != null
                || edit.ShapeGeometry != null
                || edit.ShapeVisualStyle != null
                || edit.ShapeVisibility != null
                || edit.ShapeMetadata != null
                || edit.PictureFormatting != null
                || edit.TextFrame != null;
            bool patchedPrimaryFopt = !rewritePrimaryFopt;
            bool patchedFsp = edit.ShapeTransform == null;
            bool patchedGroupCoordinate = edit.GroupCoordinate == null;
            bool patchedPictureRecolor = edit.PictureFormatting == null;
            bool hasPrimaryFopt = shapeContainer.Children.Any(
                child => child.Type == OfficeArtFopt);
            bool hasTertiaryFopt = shapeContainer.Children.Any(
                child => child.Type == OfficeArtTertiaryFopt);
            bool patchedText = edit.TextReplacement == null
                && edit.TextPatch == null && edit.RulerPatch == null;
            bool patchedShapeInteractions = edit.Interactions == null;
            bool patchedAnimation = !edit.RewriteAnimation;
            bool patchedPlaceholder = !edit.RewritePlaceholder;
            bool patchedStyle9 = !rewriteStyle9;
            bool appendedShapeInteractions = false;
            bool appendedAnimation = false;
            bool sawClientData = false;
            bool patchedProperties = edit.Properties == null;
            foreach (LegacyPptRecord child in shapeContainer.Children) {
                if (!patchedProperties && !hasPrimaryFopt && child.Type == OfficeArtFsp) {
                    children.Add(child.CopyRecordBytes());
                    children.Add(edit.Properties!.Apply(null));
                    patchedProperties = true;
                    continue;
                }
                if (edit.Properties != null && child.Type is OfficeArtFopt or OfficeArtTertiaryFopt) {
                    children.Add(edit.Properties.Apply(child));
                    patchedProperties |= child.Type == OfficeArtFopt;
                    continue;
                }
                if (!patchedGroupCoordinate
                    && child.Type == OfficeArtFspgr) {
                    byte[] coordinates = LegacyPptWriter.BuildPreservedGroupCoordinateRecord(child, edit.GroupCoordinate!);
                    // The unit follows from these values, and the shapes that stay as they are keep the old one.
                    if (LegacyPptGroupCoordinates.UsesEmus(LegacyPptRecordReader.ReadSingle(coordinates, 0,
                            new LegacyPptImportOptions())) != LegacyPptGroupCoordinates.UsesEmus(child)) {
                        bytes = shapeContainer.CopyRecordBytes();
                        return false;
                    }
                    children.Add(coordinates);
                    patchedGroupCoordinate = true;
                } else if (child.Type == OfficeArtFsp
                    && (!patchedFsp
                        || !hasPrimaryFopt && !patchedPrimaryFopt)) {
                    children.Add(!patchedFsp
                        ? LegacyPptWriter.BuildPreservedFspRecord(
                            child, edit.ShapeTransform!)
                        : child.CopyRecordBytes());
                    patchedFsp = true;
                    if (!hasPrimaryFopt && !patchedPrimaryFopt) {
                        byte[]? primary = LegacyPptWriter
                            .BuildPreservedShapeFoptRecord(null,
                                edit.ShapeTransform
                                    ?? edit.ShapeGeometry
                                    ?? edit.ShapeVisualStyle
                                    ?? edit.ShapeVisibility
                                    ?? edit.ShapeMetadata
                                    ?? (PowerPointShape?)edit.PictureFormatting
                                    ?? edit.TextFrame!,
                                edit.ShapeTransform != null,
                                edit.ShapeGeometry != null,
                                edit.ShapeVisualStyle != null,
                                edit.PictureFormatting != null,
                                edit.TextFrame != null,
                                edit.ShapeMetadata != null,
                                edit.ShapeVisibility != null);
                        if (primary != null) children.Add(primary);
                        patchedPrimaryFopt = true;
                    }
                } else if (!patchedAnchor && edit.Bounds.HasValue
                    && (child.Type == OfficeArtClientAnchor
                        || child.Type == OfficeArtChildAnchor)) {
                    children.Add(BuildAnchor(child.Type, child.Instance,
                        edit.Bounds.Value, anchorUsesEmus));
                    patchedAnchor = true;
                } else if (!patchedPrimaryFopt
                           && child.Type == OfficeArtFopt) {
                    byte[]? primary = LegacyPptWriter
                        .BuildPreservedShapeFoptRecord(child,
                            edit.ShapeTransform ?? edit.ShapeVisualStyle
                                ?? edit.ShapeVisibility
                                ?? edit.ShapeMetadata
                                ?? edit.ShapeGeometry
                                ?? (PowerPointShape?)edit.PictureFormatting
                                ?? edit.TextFrame!,
                            edit.ShapeTransform != null,
                            edit.ShapeGeometry != null,
                            edit.ShapeVisualStyle != null,
                            edit.PictureFormatting != null,
                            edit.TextFrame != null,
                            edit.ShapeMetadata != null,
                            edit.ShapeVisibility != null);
                    if (primary != null) children.Add(primary);
                    patchedPrimaryFopt = true;
                    if (edit.PictureFormatting != null
                        && !hasTertiaryFopt) {
                        byte[]? tertiary = LegacyPptWriter
                            .BuildPreservedPictureTertiaryFoptRecord(null,
                                edit.PictureFormatting!);
                        if (tertiary != null) children.Add(tertiary);
                        patchedPictureRecolor = true;
                    }
                } else if (child.Type == OfficeArtTertiaryFopt
                           && (!patchedPictureRecolor
                               || edit.ShapeVisibility != null)) {
                    byte[]? tertiary = LegacyPptWriter
                        .BuildPreservedTertiaryFoptRecord(child,
                            patchedPictureRecolor
                                ? null
                                : edit.PictureFormatting,
                            edit.ShapeVisibility);
                    if (tertiary != null) children.Add(tertiary);
                    if (edit.PictureFormatting != null) {
                        patchedPictureRecolor = true;
                    }
                } else if (!patchedText
                           && child.Type == OfficeArtClientTextbox) {
                    bool rewritten = edit.TextReplacement != null
                        ? TryReplaceTextBoxText(child, edit.TextReplacement,
                            out byte[] textbox)
                        : TryPatchTextBox(child, edit, out textbox);
                    if (!rewritten) {
                        bytes = shapeContainer.CopyRecordBytes();
                        return false;
                    }
                    children.Add(textbox);
                    patchedText = true;
                } else if (child.Type == OfficeArtClientData
                           && (edit.Interactions != null
                               || edit.RewriteAnimation
                               || edit.RewritePlaceholder
                               || rewriteStyle9)) {
                    sawClientData = true;
                    byte[] clientData = child.CopyRecordBytes();
                    LegacyPptRecord rewrittenClientData = child;
                    if (rewriteStyle9) {
                        if (!TryRewriteClientDataStyle9(
                                rewrittenClientData,
                                edit.TextPatch!.ExtendedStyle,
                                out clientData)) {
                            bytes = shapeContainer.CopyRecordBytes();
                            return false;
                        }
                        rewrittenClientData = LegacyPptRecordReader
                            .ReadSingle(clientData, 0,
                                new LegacyPptImportOptions());
                        patchedStyle9 = true;
                    }
                    if (edit.Interactions != null
                        && !TryRewriteClientDataInteractions(
                            rewrittenClientData,
                            edit.Interactions,
                            append: !appendedShapeInteractions,
                            out clientData)) {
                        bytes = shapeContainer.CopyRecordBytes();
                        return false;
                    }
                    rewrittenClientData = LegacyPptRecordReader.ReadSingle(
                            clientData, 0,
                            new LegacyPptImportOptions());
                    if (edit.RewriteAnimation
                        && !TryRewriteClientDataAnimation(
                            rewrittenClientData,
                            append: !appendedAnimation
                                ? edit.Animation
                                : null,
                            out clientData)) {
                        bytes = shapeContainer.CopyRecordBytes();
                        return false;
                    }
                    rewrittenClientData = LegacyPptRecordReader.ReadSingle(
                        clientData, 0, new LegacyPptImportOptions());
                    if (edit.RewritePlaceholder
                        && !TryRewriteClientDataPlaceholder(
                            rewrittenClientData, edit.Placeholder,
                            out clientData)) {
                        bytes = shapeContainer.CopyRecordBytes();
                        return false;
                    }
                    children.Add(clientData);
                    if (edit.Interactions != null) {
                        appendedShapeInteractions = true;
                        patchedShapeInteractions = true;
                    }
                    if (edit.RewriteAnimation) {
                        appendedAnimation |= edit.Animation != null;
                        patchedAnimation = true;
                    }
                    if (edit.RewritePlaceholder) {
                        patchedPlaceholder = true;
                    }
                } else {
                    children.Add(child.CopyRecordBytes());
                }
            }
            if (!sawClientData
                && (edit.Interactions != null
                    || edit.RewriteAnimation || edit.RewritePlaceholder
                    || rewriteStyle9)) {
                var clientChildren = new List<byte[]>();
                if (edit.Placeholder != null) {
                    clientChildren.Add(LegacyPptWriter
                        .BuildPlaceholderAtom(edit.Placeholder.Position,
                            edit.Placeholder.Type,
                            edit.Placeholder.Size));
                }
                if (edit.Animation != null) {
                    clientChildren.Add(LegacyPptWriter
                        .BuildAnimationInfoRecord(edit.Animation));
                }
                if (edit.Interactions != null) {
                    clientChildren.AddRange(edit.Interactions.Select(LegacyPptWriter
                            .BuildInteractiveInfoRecord));
                    patchedShapeInteractions = true;
                }
                if (rewriteStyle9 && edit.TextPatch!.ExtendedStyle is { } style9) {
                    clientChildren.Add(LegacyPptWriter
                        .BuildShapePpt9ProgrammableTagsRecord(style9));
                }
                patchedStyle9 = true;
                patchedAnimation = true;
                patchedPlaceholder = true;
                if (clientChildren.Count > 0) {
                    children.Add(BuildRecord(version: 0x0F, instance: 0,
                        OfficeArtClientData, Concat(clientChildren)));
                }
            }
            if (!patchedText && edit.TextPatch != null && !shapeContainer.Children.Any(child => child.Type == OfficeArtClientTextbox)
                && edit.TextPatch.TryApply(new[] { ReadRecord(BuildRecord(version: 0, instance: 0, RecordTextHeader,
                    BitConverter.GetBytes((uint)LegacyPptTextType.Other))) }, includeRuler: true, out List<byte[]> newText)) {
                children.Add(BuildRecord(version: 0x0F, instance: 0, OfficeArtClientTextbox, Concat(newText)));
                patchedText = true;
            }
            if (!patchedProperties || !patchedAnchor || !patchedPrimaryFopt || !patchedFsp
                || !patchedGroupCoordinate
                || !patchedPictureRecolor || !patchedText
                || !patchedShapeInteractions || !patchedAnimation
                || !patchedPlaceholder || !patchedStyle9) {
                bytes = shapeContainer.CopyRecordBytes();
                return false;
            }
            bytes = BuildRecord(shapeContainer.Version,
                shapeContainer.Instance, shapeContainer.Type,
                Concat(children));
            if (edit.TableCopy != null) bytes = RewriteTableCopy(bytes, edit.TableCopy);
            return true;
        }

        private static bool TryPatchTextBox(LegacyPptRecord textbox, ProjectedShapeEdit edit, out byte[] bytes) {
            bool patched = textbox.Version == 0x0F;
            var children = new List<byte[]>();
            if (patched) {
                patched = edit.TextPatch != null
                    ? edit.TextPatch.TryApply(textbox.Children, includeRuler: true, out children)
                    : edit.RulerPatch!.TryApplyRuler(textbox.Children.Select(child => child.CopyRecordBytes()).ToList(), out children);
            }
            bytes = patched
                ? BuildRecord(textbox.Version, textbox.Instance, textbox.Type, Concat(children))
                : textbox.CopyRecordBytes();
            return patched;
        }
    }
}
