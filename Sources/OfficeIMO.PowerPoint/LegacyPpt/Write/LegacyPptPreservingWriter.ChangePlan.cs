using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using System.Text;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private static bool TryBuildModifiedPersistObjects(PowerPointDocument presentation,
            LegacyPptPackageView view,
            out IReadOnlyDictionary<uint, byte[]> modifiedPersistObjects,
            out IReadOnlyList<uint> currentSlideIds,
            out byte[]? replacementPicturesStream,
            out string? refusal) {
            refusal = null;
            var rewritten = new Dictionary<uint, byte[]>();
            var slideIds = new List<uint>(presentation.Slides.Count);
            modifiedPersistObjects = rewritten;
            currentSlideIds = slideIds;
            replacementPicturesStream = null;
            LegacyPptPackage? package = presentation.LegacyPptPackage;
            LegacyPptProjectionMap? projectionMap = presentation.LegacyPptProjectionMap;
            if (package == null || projectionMap == null || presentation.Slides.Count > 4082) return false;
            if (!presentation.HasOnlyLegacyPptPreservableChangesIn(view, out string? changedSlide)) {
                refusal = DescribeUnmappedChange(presentation, projectionMap, changedSlide);
                return false;
            }
            if (LegacyPptWriter.HasModernComments(presentation)
                || !LegacyPptWriter.TryReadAllClassicComments(view, presentation,
                    out IReadOnlyDictionary<string,
                        IReadOnlyList<LegacyPptWriter.LegacyPptWriterComment>> commentsBySlide,
                    out _)) {
                return false;
            }
            var soundCatalog = new LegacyPptWriter.LegacyPptWriterSoundCatalog(
                projectionMap.Sounds, projectionMap.SoundIdSeed);
            if (!LegacyPptWriter.TryReadInteractions(view, presentation.Slides,
                    soundCatalog,
                    out LegacyPptWriter.LegacyPptWriterInteractionCatalog interactionCatalog,
                    out _, ignoreLinkColor: true)
                || !LegacyPptWriter.TryReadClassicAnimations(view, presentation.Slides,
                    soundCatalog,
                    out LegacyPptWriter.LegacyPptWriterAnimationCatalog animationCatalog,
                    out _)
                || !LegacyPptWriter.TryReadCustomShows(view, presentation,
                    out LegacyPptWriter.LegacyPptWriterCustomShowCatalog customShows,
                    out _)
                || !TryCreateInteractionContext(presentation, package, projectionMap,
                    interactionCatalog, out PreservingInteractionContext interactionContext)) {
                return false;
            }
            if (!TryCreateTextFontCatalog(package,
                    out LegacyPptWriter.LegacyPptWriterFontCatalog
                        textFonts)) return false;
            if (presentation.LegacyPptImportDiagnostics.Any(diagnostic =>
                    diagnostic.Code.StartsWith("ppt-picture-bullet",
                        StringComparison.Ordinal))
                || !LegacyPptWriter.TryReadPictureBulletCatalog(view, presentation, omitUnsupported: false,
                    out LegacyPptWriter
                        .LegacyPptWriterPictureBulletCatalog pictureBullets,
                    out _, projectionMap.PictureBullets)) return false;
            bool customShowsChanged = !CustomShowsEqual(projectionMap, customShows);
            if (customShowsChanged && !projectionMap.CanEditCustomShows) return false;

            try {
                var oleObjectEdits = new List<LegacyPptOleObjectEdit>();
                var outlineTextEdits = new List<OutlineTextEdit>();
                int slideNumber = 0;
                using var original = new OriginalPresentation(package, projectionMap);
                var shapeIds = new ShapeIdAllocator(package);
                var tableContext = new TableEditContext(original, textFonts, pictureBullets, interactionCatalog, interactionContext,
                    projectionMap, shapeIds,
                    // What PowerPoint counts from when the first slide has another number is not known.
                    view.Presentation.Root.Attribute("firstSlideNum") is null or "1"
                        ? view.SlideParts.Select(part => part.Name).ToArray() : Array.Empty<string>());
                var pictureStore = new PreservingPictureStoreUpdate(package);
                if (!TryBuildModifiedMasterPersistObjects(presentation, view, package,
                        projectionMap, rewritten, original, textFonts,
                        pictureBullets, pictureStore)) {
                    return false;
                }
                if (!TryBuildModifiedTitleMasterPersistObjects(presentation,
                        view, package, projectionMap, rewritten, original, textFonts,
                        pictureBullets, pictureStore)) {
                    return false;
                }
                if (!TryBuildModifiedSpecialMasterPersistObjects(presentation,
                        view, package, projectionMap, rewritten, original, textFonts,
                        pictureBullets, pictureStore)) {
                    return false;
                }

                var currentSlideOrder = new List<LegacyPptSlideProjection>(presentation.Slides.Count);
                var addedSlides = new List<PowerPointSlide>();
                var materializedLayoutDrawingUpdates = new Dictionary<uint,
                    MaterializedLayoutDrawingUpdate>();
                bool encounteredAddedSlide = false;
                foreach (PowerPointSlide slide in presentation.Slides) {
                    slideNumber++;
                    if (!projectionMap.TryGetSlide(slide, out LegacyPptSlideProjection? slideProjection)
                        || slideProjection == null) {
                        if (!LegacyPptWritePreflight.CanWriteSlideLosslessly(slide)) return false;
                        encounteredAddedSlide = true;
                        addedSlides.Add(slide);
                        continue;
                    }
                    if (encounteredAddedSlide
                        || !package.PersistObjects.TryGetValue(slideProjection.PersistId,
                            out LegacyPptPersistObject? persistObject)
                        || persistObject == null) {
                        return false;
                    }
                    currentSlideOrder.Add(slideProjection);
                    slideIds.Add(slideProjection.SlideId);
                    LegacyPptPartView slideView = view.Part(slide.PartRef.Name);

                    string currentNotes = slide.Notes.TryGetText(out string noteText)
                        ? NormalizeLogicalText(noteText)
                        : string.Empty;
                    if (slideProjection.Notes == null) {
                        if (currentNotes.Length > 0) return false;
                    } else {
                        LegacyPptPartView notesView = slideView.NotesSlide;
                        if (notesView.IsNone) {
                            throw new InvalidDataException(
                                "The projected binary notes page has no notes-slide part.");
                        }
                        bool notesTextChanged = !string.Equals(currentNotes,
                            NormalizeLogicalText(slideProjection.Notes.Text),
                            StringComparison.Ordinal);
                        bool notesMasterObjectsChanged = !slideProjection.Notes
                            .MasterObjectsMatch(notesView);
                        bool notesThemeChanged = !slideProjection.Notes
                            .ThemeMatches(notesView);
                        if (notesThemeChanged && notesView.ThemeOverride.Root.IsNone) {
                            return false;
                        }
                        bool notesBackgroundChanged = !slideProjection.Notes
                            .BackgroundMatches(notesView);
                        LegacyPptWriter.LegacyPptWriterBackground?
                            currentNotesBackground = null;
                        if (notesBackgroundChanged
                            && (!LegacyPptWriter.TryReadBackground(presentation,
                                    notesView, out currentNotesBackground, out _)
                                || currentNotesBackground == null)) {
                            return false;
                        }
                        if (notesTextChanged || notesMasterObjectsChanged
                            || notesThemeChanged
                            || notesBackgroundChanged) {
                            if (!package.PersistObjects.TryGetValue(
                                    slideProjection.Notes.PersistId,
                                    out LegacyPptPersistObject? notesPersistObject)
                                || notesPersistObject == null) {
                                return false;
                            }
                            LegacyPptRecord notesRecord = LegacyPptRecordReader
                                .ReadSingle(notesPersistObject.RecordBytes, 0,
                                    new LegacyPptImportOptions());
                            byte[] notesBytes = notesRecord.CopyRecordBytes();
                            if (notesTextChanged
                                && !TryRewriteNotesRecord(notesRecord,
                                    slideProjection.Notes.Text, currentNotes,
                                    out notesBytes)) {
                                return false;
                            }
                            if (notesMasterObjectsChanged) {
                                LegacyPptRecord inheritanceRecord =
                                    LegacyPptRecordReader.ReadSingle(notesBytes,
                                        0, new LegacyPptImportOptions());
                                notesBytes = LegacyPptWriter
                                    .BuildPreservedMasterObjectInheritanceRecord(
                                        inheritanceRecord,
                                        notesView.Root.Bool("showMasterSp") != false);
                            }
                            if (notesBackgroundChanged) {
                                LegacyPptRecord backgroundRecord =
                                    LegacyPptRecordReader.ReadSingle(notesBytes,
                                        0, new LegacyPptImportOptions());
                                if (!pictureStore.TryPrepareBackground(
                                        backgroundRecord,
                                        currentNotesBackground!)) return false;
                                notesBytes = LegacyPptWriter
                                    .BuildPreservedBackgroundRecord(
                                        backgroundRecord,
                                        currentNotesBackground!,
                                        pictureStore.Catalog);
                            }
                            if (notesThemeChanged) {
                                LegacyPptRecord themedRecord =
                                    LegacyPptRecordReader.ReadSingle(notesBytes,
                                        0, new LegacyPptImportOptions());
                                notesBytes = LegacyPptWriter
                                    .BuildPreservedThemeRecord(themedRecord,
                                        notesView, slideProjection.Notes
                                            .GetChangedClassicColorSlots(
                                                notesView));
                            }
                            rewritten.Add(slideProjection.Notes.PersistId,
                                notesBytes);
                        }
                    }

                    LegacyPptPartView ordinaryLayoutPart = slideView.SlideLayout;
                    bool ordinaryLayoutShapesChanged = !ordinaryLayoutPart.IsNone
                        && projectionMap
                            .IsEditableProjectedOrdinaryLayoutPart(
                                ordinaryLayoutPart.Name)
                        && !projectionMap.OrdinaryLayoutMatches(
                            ordinaryLayoutPart);
                    bool ordinaryLayoutTypeChanged = !ordinaryLayoutPart.IsNone
                        && projectionMap
                            .IsEditableProjectedOrdinaryLayoutPart(
                                ordinaryLayoutPart.Name)
                        && !projectionMap.OrdinaryLayoutTypeMatches(
                            ordinaryLayoutPart);
                    IReadOnlyList<PowerPointShape> writableShapes =
                        LegacyPptWriter.ReadSlideShapesForWrite(slide,
                            out string? layoutShapeReason);
                    if (layoutShapeReason != null) return false;
                    IReadOnlyList<uint> addedLayoutShapeIds =
                        Array.Empty<uint>();
                    if (ordinaryLayoutShapesChanged
                        && !projectionMap
                            .TryGetOrdinaryLayoutAddedShapeIds(
                                ordinaryLayoutPart,
                                out addedLayoutShapeIds)) return false;
                    var addedLayoutShapeIdSet = new HashSet<uint>(
                        addedLayoutShapeIds);
                    IReadOnlyList<PowerPointShape> materializedLayoutShapes =
                        writableShapes.Where(shape =>
                            LegacyPptWriter.IsLayoutShape(shape)
                            && shape.Id.HasValue
                            && addedLayoutShapeIdSet.Contains(
                                shape.Id.Value)).ToArray();
                    if (materializedLayoutShapes.Count
                        != addedLayoutShapeIdSet.Count) return false;
                    uint currentLayoutType = unchecked((uint)
                        LegacyPptWriter.MapSlideLayout(slide,
                            writableShapes));
                    byte[] currentLayoutPlaceholderTypes = LegacyPptWriter
                        .BuildLayoutPlaceholderTypes(slide, writableShapes);
                    bool layoutContractChanged = ordinaryLayoutTypeChanged
                        || ordinaryLayoutShapesChanged
                        && !slideProjection.LayoutContractMatches(
                            currentLayoutType,
                            currentLayoutPlaceholderTypes);

                    PowerPointShape[] shapes = LegacyPptWriter
                        .FlattenShapeTreeForWrite(slide.Shapes,
                            out string? groupShapeReason)
                        .ToArray();
                    if (groupShapeReason != null) return false;
                    if (shapes.Length != slideProjection.Shapes.Count) {
                        refusal = $"Slide {slideNumber} has shapes that were added or removed.";
                        return false;
                    }
                    LegacyPptRecord? editedSlide = null;
                    var editsByOfficeArtId = new Dictionary<uint, ProjectedShapeEdit>();
                    foreach (PowerPointShape shape in shapes) {
                        uint? openXmlShapeId = shape.Id;
                        if (!openXmlShapeId.HasValue
                            || !slideProjection.TryGetShape(openXmlShapeId.Value,
                                out LegacyPptShapeProjection? shapeProjection)
                            || shapeProjection == null
                            || !MatchesProjectedKind(shape, shapeProjection.Kind)) {
                            refusal = DescribeRefusal(slideNumber, shape, "it was replaced by another kind of shape");
                            return false;
                        }
                        LegacyPptProjectedShape projected = LegacyPptProjectedShape.Resolve(view, shape);
                        if (shape is PowerPointEmbeddedObject) {
                            if (shapeProjection.OleObject == null
                                || !shapeProjection.OleObject.TryGetChange(
                                    projected.Part, projected.Element,
                                    out LegacyPptOleObjectEdit? oleEdit)) {
                                return false;
                            }
                            if (oleEdit != null) {
                                if (oleEdit.StorageChanged) {
                                    rewritten[oleEdit.Projection.Source
                                        .PersistId] = LegacyPptWriter
                                        .BuildOleObjectStorageRecord(
                                            oleEdit.StorageBytes);
                                }
                                if (oleEdit.MetadataChanged) {
                                    oleObjectEdits.Add(oleEdit);
                                }
                            }
                        }
                        LegacyPptBounds? changedBounds = GetChangedBounds(shape, shapeProjection);
                        LegacyPptWriter.LegacyPptWriterPlaceholder? currentPlaceholder = null;
                        bool placeholderChanged = !shapeProjection.PlaceholderMatches(projected);
                        if (placeholderChanged && !LegacyPptWriter.TryReadPlaceholderForWrite(shape,
                                LegacyPptWriter.LegacyPptWriterShapeContext.Slide,
                                out currentPlaceholder, out _)) {
                            return false;
                        }
                        PowerPointShape? changedShapeTransform = null;
                        if (shapeProjection.CanEditShapeTransform
                            && !shapeProjection.ShapeTransformMatches(projected)) {
                            if (!LegacyPptWriter.TryReadShapeTransform(shape,
                                    out _, out _)) {
                                return false;
                            }
                            changedShapeTransform = shape;
                        }
                        PowerPointShape? changedShapeGeometry = null;
                        if (shapeProjection.CanEditShapeGeometry
                            && !shapeProjection.ShapeGeometryMatches(projected)) {
                            if (LegacyPptShapeProjection
                                    .CreateShapeGeometryFingerprint(projected)
                                == null) {
                                return false;
                            }
                            changedShapeGeometry = shape;
                        }
                        PowerPointGroupShape? changedGroupCoordinate = null;
                        if (shapeProjection.CanEditGroupCoordinate
                            && !shapeProjection.GroupCoordinateMatches(projected)) {
                            if (shape is not PowerPointGroupShape group
                                || LegacyPptShapeProjection
                                    .CreateGroupCoordinateFingerprint(projected)
                                == null) {
                                return false;
                            }
                            changedGroupCoordinate = group;
                        }
                        PowerPointShape? changedShapeVisualStyle = null;
                        if (shapeProjection.CanEditShapeVisualStyle
                            && !shapeProjection.ShapeVisualStyleMatches(
                                projected)) {
                            if (!LegacyPptWriter.TryReadShapeVisualStyle(shape,
                                    out _, out _)) {
                                return false;
                            }
                            changedShapeVisualStyle = shape;
                        }
                        PowerPointShape? changedShapeVisibility = null;
                        if (shapeProjection.CanEditShapeVisibility
                            && !shapeProjection.ShapeVisibilityMatches(shape)) {
                            if (!LegacyPptWriter
                                    .TryReadShapeVisibilityForWrite(shape,
                                        out _, out _)) {
                                return false;
                            }
                            changedShapeVisibility = shape;
                        }
                        PowerPointShape? changedShapeMetadata = null;
                        if (!shapeProjection.ShapeMetadataMatches(shape)) {
                            if (!shapeProjection.CanEditShapeMetadata
                                || !LegacyPptWriter
                                    .TryReadShapeMetadataForWrite(shape,
                                        out _, out _)) {
                                return false;
                            }
                            changedShapeMetadata = shape;
                        }
                        PowerPointImage? changedPictureFormatting = null;
                        if (shape is PowerPointImage picture
                            && shapeProjection.CanEditPictureFormatting
                            && !shapeProjection.PictureFormattingMatches(
                                projected)) {
                            if (!LegacyPptWriter.TryValidatePictureForWrite(
                                    picture, out _)) {
                                return false;
                            }
                            changedPictureFormatting = picture;
                        }
                        TableCopyEdit? tableCopy = null;
                        if (shape is PowerPointTable && !shapeProjection.TableMatches(projected)) {
                            editedSlide ??= LegacyPptRecordReader.ReadSingle(persistObject.RecordBytes, 0, new LegacyPptImportOptions());
                            if (!TryAddTableEdits(tableContext, slideProjection, editedSlide, shapeProjection, projected, changedBounds,
                                    editsByOfficeArtId, out tableCopy, out string? tableReason)) {
                                refusal = DescribeRefusal(slideNumber, shape, tableReason!);
                                return false;
                            }
                        }
                        if (shape is PowerPointTable && (tableCopy != null || changedBounds.HasValue)) {
                            tableCopy ??= new TableCopyEdit(LegacyPptWriter.TableElementForWrite(projected.Element), projected.Part, tableContext.SlideNames);
                            if (tableCopy.Layout == null) {
                                tableCopy.Bounds = changedBounds;
                                GrowRows(tableContext, slideProjection, shapeProjection, projected, tableCopy);
                            }
                            changedBounds = tableCopy.Bounds;
                        }
                        PowerPointTextBox? changedTextFrame = null;
                        LegacyPptTextReplacement? textReplacement = null;
                        TextPatch? textPatch = null;
                        LegacyPptWriter.LegacyPptWriterShapeInteractions currentInteractions =
                            interactionCatalog.Get(shape);
                        if (!shapeProjection.CanEditInteractions
                            && currentInteractions.HasInteractions) {
                            refusal = DescribeRefusal(slideNumber, shape,
                                "its original link or action has settings that cannot be written back");
                            return false;
                        }
                        if (shape is PowerPointTextBox textBox) {
                            if (!shapeProjection.TextFrameMatches(projected)) {
                                if (!shapeProjection.CanEditTextFrame
                                    || !LegacyPptWriter
                                        .TryReadTextFrameForWrite(textBox,
                                            out _, out _)) {
                                    refusal = DescribeRefusal(slideNumber, shape,
                                        "its original text box settings have no counterpart to change them with");
                                    return false;
                                }
                                changedTextFrame = textBox;
                            }
                            bool formattingMatches = MatchesProjectedTextFormatting(projected, shapeProjection);
                            bool textMatches = string.Equals(
                                NormalizeLogicalText(LegacyPptWriter.ReadLogicalTextForWrite(textBox)),
                                NormalizeLogicalText(shapeProjection.Text), StringComparison.Ordinal);
                            if (!textMatches) {
                                textReplacement = CreateTextReplacement(projected, shapeProjection,
                                    formattingMatches, currentInteractions);
                            }
                            // Links move with changed text, or go with it when all of it was replaced.
                            bool linksMatch = !shapeProjection.CanEditInteractions
                                || textReplacement?.ReplacesAll == true
                                || TextInteractionsEqual(shapeProjection, currentInteractions,
                                    interactionCatalog, projectionMap, textReplacement);
                            if (!linksMatch) textReplacement = null;
                            if (textReplacement == null && (!textMatches || !formattingMatches || !linksMatch)
                                && !TryCreateTextPatch(original, projected, shapeProjection, textFonts, pictureBullets,
                                    shapeProjection.CanEditInteractions
                                        ? PairLinks(shapeProjection.TextInteractions, currentInteractions,
                                            interactionContext, interactionCatalog, projectionMap)
                                        : null,
                                    out textPatch, out string? textReason)) {
                                refusal = DescribeRefusal(slideNumber, shape, textReason!);
                                return false;
                            }
                        }
                        bool shapeInteractionsChanged = shapeProjection.CanEditInteractions
                            && !ShapeInteractionsEqual(shapeProjection, currentInteractions,
                                interactionCatalog, projectionMap);
                        IReadOnlyList<LegacyPptWriter.LegacyPptWriterInteraction>? interactionEdit = shapeInteractionsChanged
                            ? interactionContext.Remap(currentInteractions).ShapeInteractions
                            : null;
                        LegacyPptWriter.LegacyPptWriterAnimation? currentAnimation =
                            animationCatalog.Get(shape);
                        bool animationChanged = !AnimationsEqual(
                            shapeProjection.Animation, currentAnimation);
                        if (animationChanged && !shapeProjection.CanEditAnimation) {
                            refusal = DescribeRefusal(slideNumber, shape,
                                "its original animation has settings that cannot be written back");
                            return false;
                        }
                        if (changedBounds.HasValue
                            || textReplacement != null
                            || textPatch != null
                            || changedTextFrame != null
                            || placeholderChanged
                            || changedShapeTransform != null
                            || changedShapeGeometry != null
                            || changedGroupCoordinate != null
                            || changedShapeVisualStyle != null
                            || changedShapeVisibility != null
                            || changedShapeMetadata != null
                            || changedPictureFormatting != null
                            || interactionEdit != null || animationChanged) {
                            editsByOfficeArtId.Add(shapeProjection.OfficeArtShapeId,
                                new ProjectedShapeEdit(changedBounds, interactionEdit,
                                    animationChanged, currentAnimation,
                                    placeholderChanged, currentPlaceholder));
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .ShapeTransform = changedShapeTransform;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .ShapeGeometry = changedShapeGeometry;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .GroupCoordinate = changedGroupCoordinate;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .ShapeVisualStyle = changedShapeVisualStyle;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .ShapeVisibility = changedShapeVisibility;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .ShapeMetadata = changedShapeMetadata;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .TextPatch = textPatch;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .TextFrame = changedTextFrame;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .PictureFormatting = changedPictureFormatting;
                            editsByOfficeArtId[shapeProjection.OfficeArtShapeId]
                                .TextReplacement = textReplacement;
                        }
                        if (tableCopy != null) {
                            EditOf(editsByOfficeArtId, shapeProjection.OfficeArtShapeId).TableCopy = tableCopy;
                        }
                    }
                    if (editsByOfficeArtId.Count > 0) {
                        editedSlide ??= LegacyPptRecordReader.ReadSingle(persistObject.RecordBytes, 0,
                            new LegacyPptImportOptions());
                        MoveOutlineTextEdits(editedSlide, slideProjection, editsByOfficeArtId, outlineTextEdits);
                    }
                    bool? hidden = slide.Hidden == slideProjection.Hidden ? null : slide.Hidden;
                    bool currentFollowsMasterObjects = slideView.Root
                        .Bool("showMasterSp") != false;
                    bool? followsMasterObjects = slideProjection
                        .MasterObjectsMatch(slideView)
                        ? null
                        : currentFollowsMasterObjects;
                    LegacyPptWriter.LegacyPptWriterHeaderFooter? currentHeaderFooter =
                        LegacyPptWriter.ReadSlideHeaderFooter(slideView);
                    LegacyPptWriter.LegacyPptWriterHeaderFooter? originalHeaderFooter =
                        slideProjection.HeaderFooter;
                    bool headerFooterChanged = originalHeaderFooter == null
                        ? currentHeaderFooter != null
                        : !originalHeaderFooter.IsEquivalentTo(currentHeaderFooter);
                    if (!LegacyPptWriter.TryReadTransition(slide, soundCatalog,
                            out LegacyPptWriter.LegacyPptWriterTransition? currentTransition,
                            out _)) return false;
                    LegacyPptWriter.LegacyPptWriterTransition? originalTransition =
                        LegacyPptWriter.LegacyPptWriterTransition.FromLegacyProjection(
                            slideProjection.Transition);
                    bool transitionChanged = originalTransition == null
                        ? currentTransition != null
                        : !originalTransition.IsEquivalentTo(currentTransition);
                    IReadOnlyList<LegacyPptWriter.LegacyPptWriterComment> currentComments =
                        commentsBySlide[slideView.Name];
                    bool commentsChanged = !CommentsEqual(slideProjection.Comments,
                        currentComments);
                    bool themeChanged = !slideProjection.ThemeMatches(slideView);
                    if (themeChanged && LegacyPptSlideProjection
                            .EffectiveThemeOverride(slideView).Root.IsNone) {
                        return false;
                    }
                    bool backgroundChanged = !slideProjection.BackgroundMatches(slideView);
                    if (backgroundChanged && !slideProjection.HasExplicitBackground
                        && slideView.Root.Child(LegacyPptXml.P, "cSld").Child(LegacyPptXml.P, "bg").IsNone
                        && !slideView.SlideLayout.IsNone
                        && projectionMap.TryGetTitleMaster(slideView.SlideLayout.Name, out _)) {
                        backgroundChanged = false;
                    }
                    LegacyPptWriter.LegacyPptWriterBackground? currentBackground = null;
                    if (backgroundChanged
                        && (!LegacyPptWriter.TryReadBackground(slide,
                                out currentBackground, out _)
                            || currentBackground == null)) {
                        return false;
                    }
                    bool hasSlideRecordChanges = editsByOfficeArtId.Count > 0
                        || hidden.HasValue || followsMasterObjects.HasValue
                        || headerFooterChanged
                        || transitionChanged || commentsChanged
                        || layoutContractChanged;
                    if (!hasSlideRecordChanges && !backgroundChanged
                        && !themeChanged
                        && materializedLayoutShapes.Count == 0) continue;

                    LegacyPptRecord slideRecord = editedSlide ?? LegacyPptRecordReader.ReadSingle(
                        persistObject.RecordBytes, 0, new LegacyPptImportOptions());
                    byte[] slideBytes = slideRecord.CopyRecordBytes();
                    if (hasSlideRecordChanges) {
                        if (!TryRewriteSlide(slide, slideRecord, editsByOfficeArtId,
                                hidden, followsMasterObjects,
                                layoutContractChanged
                                    ? currentLayoutType
                                    : null,
                                layoutContractChanged
                                    ? currentLayoutPlaceholderTypes
                                    : null,
                                transitionChanged, currentTransition,
                                soundCatalog,
                                headerFooterChanged, currentHeaderFooter,
                                commentsChanged, currentComments,
                                out RecordRewrite result)
                            || !result.Changed
                            || result.PatchedShapeCount != editsByOfficeArtId.Count) {
                            refusal = $"The original records of slide {slideNumber} cannot take the edited shapes.";
                            return false;
                        }
                        slideBytes = FinishTables(shapeIds.HasChanges ? shapeIds.UpdateSlide(result.Bytes) : result.Bytes, editsByOfficeArtId);
                    }
                    if (materializedLayoutShapes.Count > 0) {
                        LegacyPptRecord layoutRecord = LegacyPptRecordReader
                            .ReadSingle(slideBytes, 0,
                                new LegacyPptImportOptions());
                        if (!TryAppendMaterializedLayoutShapes(layoutRecord,
                                materializedLayoutShapes, textFonts,
                                pictureBullets, out slideBytes,
                                out uint drawingId,
                                out MaterializedLayoutDrawingUpdate update)
                            || materializedLayoutDrawingUpdates.ContainsKey(
                                drawingId)) {
                            return false;
                        }
                        materializedLayoutDrawingUpdates.Add(drawingId,
                            update);
                    }
                    if (backgroundChanged) {
                        LegacyPptRecord backgroundRecord = LegacyPptRecordReader
                            .ReadSingle(slideBytes, 0,
                                new LegacyPptImportOptions());
                        if (!pictureStore.TryPrepareBackground(backgroundRecord,
                                currentBackground!)) return false;
                        slideBytes = LegacyPptWriter
                            .BuildPreservedBackgroundRecord(
                                backgroundRecord, currentBackground!,
                                pictureStore.Catalog);
                    }
                    if (themeChanged) {
                        LegacyPptRecord themedRecord = LegacyPptRecordReader
                            .ReadSingle(slideBytes, 0,
                                new LegacyPptImportOptions());
                        slideBytes = LegacyPptWriter.BuildPreservedThemeRecord(
                            themedRecord, slideView,
                            slideProjection.GetChangedClassicColorSlots(slideView));
                    }
                    rewritten.Add(slideProjection.PersistId, slideBytes);
                }
                bool originalTopologyChanged = !currentSlideOrder.Select(slide => slide.PersistId)
                    .SequenceEqual(projectionMap.Slides.Select(slide => slide.PersistId));
                if (addedSlides.Count > 0 || originalTopologyChanged) return false;
                if (outlineTextEdits.Count > 0) {
                    rewritten.TryGetValue(package.DocumentPersistId, out byte[]? currentDocumentBytes);
                    if (!TryRewriteOutlineTexts(package, currentDocumentBytes, outlineTextEdits,
                            out byte[] documentWithOutlineTexts)) {
                        refusal = "The original outline records cannot take the changed title or body text, its formatting or its links.";
                        return false;
                    }
                    rewritten[package.DocumentPersistId] = documentWithOutlineTexts;
                }
                if (shapeIds.HasChanges) {
                    rewritten.TryGetValue(package.DocumentPersistId, out byte[]? currentDocumentBytes);
                    if (!shapeIds.TryUpdateDocument(package, currentDocumentBytes, out byte[] documentWithShapes)) return false;
                    rewritten[package.DocumentPersistId] = documentWithShapes;
                }
                if (materializedLayoutDrawingUpdates.Count > 0) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!TryRewriteDocumentDrawingClusters(package,
                            currentDocumentBytes,
                            materializedLayoutDrawingUpdates,
                            out byte[] documentWithLayoutShapes)) {
                        return false;
                    }
                    rewritten[package.DocumentPersistId] =
                        documentWithLayoutShapes;
                }
                if (customShowsChanged) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!TryRewriteCustomShows(package, currentDocumentBytes,
                            customShows, interactionContext,
                            out byte[] documentWithCustomShows)) {
                        return false;
                    }
                    rewritten[package.DocumentPersistId] =
                        documentWithCustomShows;
                }
                if (oleObjectEdits.Count > 0) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!TryRewriteOleObjectMetadata(package,
                            currentDocumentBytes, oleObjectEdits,
                            out byte[] documentWithOleObjects)) {
                        return false;
                    }
                    rewritten[package.DocumentPersistId] =
                        documentWithOleObjects;
                }
                if (interactionContext.NewHyperlinks.Count > 0) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!TryAppendNewHyperlinks(package, currentDocumentBytes,
                            interactionContext.NewHyperlinks, out byte[] documentWithHyperlinks)) {
                        return false;
                    }
                    rewritten[package.DocumentPersistId] = documentWithHyperlinks;
                }
                if (soundCatalog.NewSounds.Count > 0) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!TryAppendNewSounds(package, currentDocumentBytes,
                            soundCatalog.NewSounds,
                            out byte[] documentWithSounds)) {
                        return false;
                    }
                    rewritten[package.DocumentPersistId] = documentWithSounds;
                }
                if (textFonts.HasAddedFonts) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!TryRewriteTextFontCollection(package,
                            currentDocumentBytes, textFonts,
                            out byte[] documentWithFonts)) return false;
                    rewritten[package.DocumentPersistId] = documentWithFonts;
                }
                ushort[] removedPictureBullets = projectionMap.ShownPictureBullets
                    .Except(pictureBullets.UsedIndexes).ToArray();
                if (pictureBullets.HasAddedEntries || removedPictureBullets.Length != 0) {
                    byte[] source = rewritten.TryGetValue(package.DocumentPersistId, out byte[]? currentDocumentBytes)
                        ? currentDocumentBytes
                        : package.PersistObjects[package.DocumentPersistId].RecordBytes;
                    if (!LegacyPptWriter.TryRewriteDocumentPictureBullets(
                            LegacyPptRecordReader.ReadSingle(source, 0, new LegacyPptImportOptions()),
                            pictureBullets, removedPictureBullets, out byte[] documentWithPictureBullets)) return false;
                    rewritten[package.DocumentPersistId] = documentWithPictureBullets;
                }
                if (!TryRewriteVbaProject(view, package,
                        projectionMap, rewritten)) {
                    return false;
                }
                if (pictureStore.HasChanges) {
                    rewritten.TryGetValue(package.DocumentPersistId,
                        out byte[]? currentDocumentBytes);
                    if (!pictureStore.TryBuildDocumentAndPictures(
                            currentDocumentBytes,
                            out byte[] documentWithPictures,
                            out replacementPicturesStream)) return false;
                    rewritten[package.DocumentPersistId] =
                        documentWithPictures;
                }
                return true;
            } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidDataException
                                                || exception is OverflowException
                                                || exception is ArgumentException
                                                || exception is InvalidOperationException
                                                || exception is NotSupportedException) {
                rewritten.Clear();
                return false;
            }
        }
    }
}
