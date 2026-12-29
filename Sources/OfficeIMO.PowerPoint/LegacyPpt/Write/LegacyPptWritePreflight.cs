using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using static OfficeIMO.PowerPoint.LegacyPpt.Write.LegacyPptWriterXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWritePreflight {
        internal static PptWritePreflightReport Analyze(PowerPointDocument presentation) {
            ArgumentNullException.ThrowIfNull(presentation);
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(presentation);
            return Analyze(view, presentation);
        }

        internal static PptWritePreflightReport Analyze(LegacyPptPackageView view,
            PowerPointDocument presentation) {
            ArgumentNullException.ThrowIfNull(view);
            ArgumentNullException.ThrowIfNull(presentation);
            var findings = new List<PptWriteFinding>();
            AddPackagePartFindings(view, presentation, findings);
            int packageFindingCount = findings.Count;
            string? refusal = null;
            bool canPreserve = presentation.CanPreserveOriginalLegacyPackage
                || LegacyPptPreservingWriter.CanWriteDocument(
                    presentation, out refusal);
            if (canPreserve) {
                AddPreservedActiveContentFindings(view, presentation, findings);
            }
            if (canPreserve && packageFindingCount == 0) {
                return new PptWritePreflightReport(findings);
            }
            if (presentation.LegacyPptPackage != null) {
                findings.Add(new PptWriteFinding(PptFeature.UnknownRecordsAndStreams,
                    "ppt-write-import-loss",
                    "The imported binary presentation contains edits that cannot be encoded without losing preserved content."
                    + (refusal == null ? string.Empty : " " + refusal)));
            }
            if (presentation.GetSections().Count > 0) {
                findings.Add(new PptWriteFinding(PptFeature.Sections, "ppt-write-sections",
                    "Presentation sections are not encoded by the native binary writer."));
            }
            bool canWriteVba = LegacyPptWriter.TryReadVbaProject(presentation,
                out byte[]? vbaProjectBytes, out string? vbaReason);
            if (!canWriteVba) {
                findings.Add(new PptWriteFinding(PptFeature.VbaProjects, "ppt-write-vba",
                    vbaReason ?? "The VBA project cannot be encoded by the native binary writer."));
            }
            if (!LegacyPptPropertySetCodec.TryCreateFreshStreams(presentation,
                    out _, out string? propertyReason)) {
                findings.Add(new PptWriteFinding(
                    PptFeature.CustomProperties,
                    "ppt-write-document-property",
                    propertyReason
                    ?? "A document property cannot be encoded by the native binary writer."));
            }
            // The masters the writer emits: every related master, listed or not.
            IReadOnlyList<LegacyPptPartView> masterParts = LegacyPptWriter.SlideMasterPartsInRelationshipOrder(view);
            int masterCount = masterParts.Count;
            LegacyPptWriter.LegacyPptWriterPictureBulletCatalog
                pictureBullets;
            if (!LegacyPptWriter.TryReadPictureBulletCatalog(view, presentation,
                    out pictureBullets,
                    out string? pictureBulletReason)) {
                findings.Add(new PptWriteFinding(
                    PptFeature.BulletsAndNumbering,
                    "ppt-write-picture-bullet",
                    pictureBulletReason
                    ?? "A picture bullet cannot be encoded by the native binary writer."));
                pictureBullets = LegacyPptWriter
                    .LegacyPptWriterPictureBulletCatalog.Empty;
            }
            if (masterCount == 0 || masterCount > LegacyPptWriter.MaxNativeMasterCount) {
                findings.Add(new PptWriteFinding(PptFeature.Masters,
                    "ppt-write-master-count",
                    masterCount == 0
                        ? "The presentation has no slide master to encode."
                        : $"The native binary writer currently supports at most {LegacyPptWriter.MaxNativeMasterCount} slide masters; the presentation contains {masterCount}."));
            }
            if (!LegacyPptWriter.CanWriteMasterTextStyles(presentation,
                    out string? masterTextStyleReason)) {
                findings.Add(new PptWriteFinding(
                    PptFeature.ParagraphFormatting,
                    "ppt-write-master-text-style",
                    masterTextStyleReason
                    ?? "A slide-master text style cannot be encoded by the native binary writer."));
            }
            LegacyPptWriter.LegacyPptWriterFontCatalog shapeTextFonts =
                LegacyPptWriter.CreateFontCatalogForWrite(view);
            for (int masterIndex = 0; masterIndex < masterParts.Count;
                 masterIndex++) {
                LegacyPptPartView masterPart = masterParts[masterIndex];
                if (!LegacyPptWriter.TryReadBackground(presentation,
                        masterPart, out _,
                        out string? masterBackgroundReason)) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Backgrounds, "ppt-write-background",
                        masterBackgroundReason
                        ?? "A slide-master background cannot be encoded by the native binary writer."));
                }
                IReadOnlyList<PowerPointShape> masterShapes = LegacyPptWriter
                    .ReadMasterShapesForWrite(presentation, masterPart,
                        out string? masterShapeReason);
                if (masterShapeReason != null) {
                    findings.Add(new PptWriteFinding(PptFeature.Masters,
                        "ppt-write-master-shape",
                        $"Slide master {masterIndex}: {masterShapeReason}"));
                }
                AddMasterShapeFindings(findings, masterShapes,
                    $"Slide master {masterIndex}",
                    LegacyPptWriter.LegacyPptWriterShapeContext.MainMaster,
                    shapeTextFonts, pictureBullets);
                if (HasDescendant(masterPart.Root, LegacyPptXml.P, "timing")
                    || HasDescendant(masterPart.Root, LegacyPptXml.P,
                        "transition")) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Animations,
                        "ppt-write-master-timing",
                        $"Slide master {masterIndex} contains transition or timing data that is not encoded by the native binary writer."));
                }
            }
            LegacyPptPartView notesMasterPart = view.NotesMaster;
            if (!notesMasterPart.IsNone
                && !LegacyPptWriter.TryReadBackground(presentation,
                    notesMasterPart, out _,
                    out string? notesBackgroundReason)) {
                findings.Add(new PptWriteFinding(
                    PptFeature.Backgrounds, "ppt-write-background",
                    notesBackgroundReason
                    ?? "The notes-master background cannot be encoded by the native binary writer."));
            }
            if (!notesMasterPart.IsNone) {
                IReadOnlyList<PowerPointShape> notesMasterShapes =
                    LegacyPptWriter.ReadMasterShapesForWrite(presentation,
                        notesMasterPart, out string? notesMasterShapeReason);
                if (notesMasterShapeReason != null) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Masters,
                        "ppt-write-notes-master-shape",
                        notesMasterShapeReason));
                }
                AddMasterShapeFindings(findings, notesMasterShapes,
                    "Notes master",
                    LegacyPptWriter.LegacyPptWriterShapeContext.NotesMaster,
                    shapeTextFonts, pictureBullets);
            }
            LegacyPptPartView handoutMasterPart = view.HandoutMaster;
            if (!handoutMasterPart.IsNone
                && !LegacyPptWriter.TryReadBackground(presentation,
                    handoutMasterPart, out _,
                    out string? handoutBackgroundReason)) {
                findings.Add(new PptWriteFinding(
                    PptFeature.Backgrounds, "ppt-write-background",
                    handoutBackgroundReason
                    ?? "The handout-master background cannot be encoded by the native binary writer."));
            }
            if (!handoutMasterPart.IsNone) {
                IReadOnlyList<PowerPointShape> handoutMasterShapes =
                    LegacyPptWriter.ReadMasterShapesForWrite(presentation,
                        handoutMasterPart, out string? handoutMasterShapeReason);
                if (handoutMasterShapeReason != null) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Masters,
                        "ppt-write-handout-master-shape",
                        handoutMasterShapeReason));
                }
                AddMasterShapeFindings(findings, handoutMasterShapes,
                    "Handout master",
                    LegacyPptWriter.LegacyPptWriterShapeContext.HandoutMaster,
                    shapeTextFonts, pictureBullets);
            }
            LegacyPptWriter.LegacyPptWriterTopology? topology = null;
            if (masterCount > 0
                && masterCount <= LegacyPptWriter.MaxNativeMasterCount) {
                int notesCount = presentation.Slides.Count(slide =>
                    LegacyPptWriter.ShouldWriteNotesPage(slide, out _));
                try {
                    topology = new LegacyPptWriter.LegacyPptWriterTopology(
                        masterCount, presentation.Slides.Count, notesCount,
                        !handoutMasterPart.IsNone);
                } catch (NotSupportedException exception) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.UnknownRecordsAndStreams,
                        "ppt-write-persist-capacity", exception.Message));
                }
            }
            if (LegacyPptWriter.HasModernComments(presentation)) {
                findings.Add(new PptWriteFinding(PptFeature.ModernComments,
                    "ppt-write-modern-comments",
                    "Modern threaded comments, replies, status, and shape anchors have no native PowerPoint 97-2003 representation."));
            }
            if (!LegacyPptWriter.TryReadAllClassicComments(presentation, out _,
                    out string? commentReason)) {
                findings.Add(new PptWriteFinding(PptFeature.Comments,
                    "ppt-write-comments",
                    commentReason ?? "Classic comments cannot be encoded by the native binary writer."));
            }
            if (!LegacyPptWriter.TryReadCustomShows(presentation, out _,
                    out string? customShowReason)) {
                findings.Add(new PptWriteFinding(PptFeature.CustomShows,
                    "ppt-write-custom-show",
                    customShowReason
                    ?? "A custom show cannot be encoded by the native binary writer."));
            }
            var externalObjectSounds = new LegacyPptWriter
                .LegacyPptWriterSoundCatalog();
            uint firstMediaObjectId = 1;
            if (!LegacyPptWriter.TryReadInteractions(view, presentation.Slides,
                    externalObjectSounds,
                    out LegacyPptWriter.LegacyPptWriterInteractionCatalog
                        interactionCatalog,
                    out string? interactionReason)) {
                findings.Add(new PptWriteFinding(PptFeature.Hyperlinks,
                    "ppt-write-interaction",
                    interactionReason ?? "A hyperlink or action cannot be encoded by the native binary writer."));
            } else {
                firstMediaObjectId = checked((uint)
                    interactionCatalog.Hyperlinks.Count + 1U);
            }
            uint firstOleObjectId = firstMediaObjectId;
            if (!LegacyPptWriter.TryReadMedia(view, presentation.Slides,
                    firstMediaObjectId, externalObjectSounds,
                    out LegacyPptWriter.LegacyPptWriterMediaCatalog
                        mediaCatalog,
                    out string? mediaReason)) {
                findings.Add(new PptWriteFinding(
                    presentation.Slides.SelectMany(slide => slide.Media)
                        .Any(media => media.Kind == PowerPointMediaKind.Video)
                        ? PptFeature.EmbeddedVideo
                        : PptFeature.Media,
                    "ppt-write-media",
                    mediaReason
                    ?? "Embedded media cannot be encoded by the native binary writer."));
            } else {
                firstOleObjectId = mediaCatalog.NextObjectId;
            }
            if (!LegacyPptWriter.TryReadOleObjects(view, presentation.Slides,
                    firstOleObjectId,
                    out LegacyPptWriter.LegacyPptWriterOleObjectCatalog
                        oleCatalog,
                    out string? oleReason)) {
                findings.Add(new PptWriteFinding(
                    PptFeature.EmbeddedOle, "ppt-write-ole",
                    oleReason
                    ?? "An embedded OLE object cannot be encoded by the native binary writer."));
            } else if (topology != null) {
                try {
                    topology.EnsurePersistObjectCapacity(checked(
                        oleCatalog.Objects.Count
                        + (canWriteVba && vbaProjectBytes != null ? 1 : 0)));
                } catch (NotSupportedException exception) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.UnknownRecordsAndStreams,
                        "ppt-write-persist-capacity", exception.Message));
                }
            }
            if (!LegacyPptWriter.TryReadPictureCatalog(view, presentation,
                    shapeTextFonts, pictureBullets,
                    convertUnsupportedTables: true,
                    out _, out PptFeature pictureFailureFeature,
                    out string? pictureReason)) {
                findings.Add(new PptWriteFinding(
                    pictureFailureFeature,
                    pictureFailureFeature == PptFeature.Charts
                        ? "ppt-write-chart"
                        : pictureFailureFeature == PptFeature.Tables
                            ? "ppt-write-table"
                        : pictureFailureFeature == PptFeature.SmartArt
                            ? "ppt-write-smartart"
                        : pictureFailureFeature == PptFeature.Backgrounds
                            ? "ppt-write-background"
                        : pictureFailureFeature == PptFeature.Layouts
                            ? "ppt-write-layout-picture"
                        : "ppt-write-picture",
                    pictureReason
                    ?? "A visual cannot be encoded by the native binary writer."));
            }
            for (int slideIndex = 0; slideIndex < presentation.Slides.Count; slideIndex++) {
                PowerPointSlide slide = presentation.Slides[slideIndex];
                IReadOnlyList<PowerPointShape> shapes = LegacyPptWriter
                    .ReadSlideShapesForWrite(slide, out string? layoutShapeReason);
                if (layoutShapeReason != null) {
                    findings.Add(new PptWriteFinding(PptFeature.Layouts,
                        "ppt-write-layout-shape", layoutShapeReason, slideIndex));
                }
                shapes = LegacyPptWriter.FlattenShapeTreeForWrite(shapes,
                    out string? groupShapeReason);
                if (groupShapeReason != null) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Groups,
                        "ppt-write-group-shape", groupShapeReason,
                        slideIndex));
                }
                if (HasUnsupportedRichNotes(view, slide)) {
                    findings.Add(new PptWriteFinding(PptFeature.RichNotes,
                        "ppt-write-rich-notes",
                        "Notes-page drawings beyond the speaker-notes body are not encoded by the native binary writer.",
                        slideIndex));
                }
                OfficeXmlNode slideRoot = view.Part(slide.PartRef.Name).Root;
                if (!LegacyPptWriter.TryReadTransition(view, slide, out _,
                        out string? transitionReason)) {
                    findings.Add(new PptWriteFinding(PptFeature.Transitions, "ppt-write-transition",
                        transitionReason ?? "The slide transition cannot be encoded by the native binary writer.",
                        slideIndex));
                }
                if (!slideRoot.Child(LegacyPptXml.P, "timing").IsNone) {
                    var animationSounds = new LegacyPptWriter.LegacyPptWriterSoundCatalog();
                    if (!LegacyPptWriter.TryReadClassicAnimations(view, new[] { slide },
                            animationSounds, out _, out string? animationReason)) {
                        findings.Add(new PptWriteFinding(PptFeature.Animations,
                            "ppt-write-timing",
                            animationReason ?? "The timing tree cannot be encoded as classic binary PowerPoint animations.",
                            slideIndex));
                    }
                }
                if (!LegacyPptWriter.TryReadBackground(slide, out _,
                        out string? backgroundReason)) {
                    findings.Add(new PptWriteFinding(PptFeature.Backgrounds, "ppt-write-background",
                        backgroundReason
                        ?? "The slide background cannot be encoded by the native binary writer.",
                        slideIndex));
                }
                for (int shapeIndex = 0; shapeIndex < shapes.Count; shapeIndex++) {
                    PowerPointShape shape = shapes[shapeIndex];
                    if (!LegacyPptWriter.TryReadPlaceholderForWrite(shape,
                            LegacyPptWriter.LegacyPptWriterShapeContext.Slide,
                            out _, out string? placeholderReason)) {
                        findings.Add(new PptWriteFinding(
                            PptFeature.Placeholders,
                            "ppt-write-placeholder",
                            placeholderReason
                            ?? "A placeholder cannot be encoded by the native binary writer.",
                            slideIndex, shapeIndex));
                    }
                    if (!IsSupportedShape(shape,
                            includeOleObjects: true,
                            includeMedia: true,
                            includePictures: true,
                            includeCharts: true,
                            includeSmartArt: true)) {
                        findings.Add(new PptWriteFinding(MapShapeFeature(shape), "ppt-write-shape",
                            $"{shape.ShapeContentType} content is outside the native writer's supported shape subset.",
                            slideIndex, shapeIndex));
                        continue;
                    }
                    if (shape is PowerPointTable table
                        && !LegacyPptWriter.TryReadTableForWrite(table,
                            shapeTextFonts, pictureBullets,
                            out string? tableReason)) {
                        findings.Add(new PptWriteFinding(
                            PptFeature.Tables,
                            "ppt-write-table",
                            tableReason
                            ?? "The DrawingML table cannot be encoded as a native binary PowerPoint table.",
                            slideIndex, shapeIndex));
                    } else if (shape is PowerPointChart) {
                        findings.Add(new PptWriteFinding(
                            PptFeature.Charts,
                            "ppt-write-chart-converted",
                            "The editable DrawingML chart will be converted to a static PNG picture in binary PowerPoint. Chart data and editability will not survive the conversion.",
                            slideIndex, shapeIndex));
                    } else if (shape is PowerPointSmartArt) {
                        findings.Add(new PptWriteFinding(
                            PptFeature.SmartArt,
                            "ppt-write-smartart-converted",
                            "The editable SmartArt diagram will be converted to a static PNG picture in binary PowerPoint. Diagram structure and editability will not survive the conversion.",
                            slideIndex, shapeIndex));
                    }
                    if (HasUnsupportedVisualStyle(shape)) {
                        findings.Add(new PptWriteFinding(PptFeature.ShapeStyles, "ppt-write-shape-style",
                            "Fill, outline, transform, effects, hyperlink, or visibility styling is not encoded.",
                            slideIndex, shapeIndex));
                    }
                    if (!LegacyPptWriter.TryReadShapeMetadataForWrite(shape,
                            out _, out string? metadataReason)) {
                        findings.Add(new PptWriteFinding(
                            PptFeature.AccessibilityMetadata,
                            "ppt-write-accessibility-metadata",
                            metadataReason
                            ?? "The shape accessibility metadata has no classic binary representation.",
                            slideIndex, shapeIndex));
                    }
                    if (LegacyPptWriter.IsLayoutShape(shape)
                        && HasUnsupportedMasterInteraction(shape)) {
                        findings.Add(new PptWriteFinding(
                            PptFeature.Layouts,
                            "ppt-write-layout-interaction",
                            "Interactions on a materialized ordinary-layout shape are not encoded by the native binary writer.",
                            slideIndex, shapeIndex));
                    }
                    if (shape is PowerPointTextBox textBox
                        && !LegacyPptWriter.TryReadTextBoxForWrite(textBox,
                            shapeTextFonts, pictureBullets,
                            out string? textReason)) {
                        findings.Add(new PptWriteFinding(PptFeature.RichText, "ppt-write-rich-text",
                            textReason
                            ?? "The text formatting cannot be encoded by the native binary writer.",
                            slideIndex, shapeIndex));
                    }
                }
            }

            foreach (var diagnostic in presentation.LegacyPptImportDiagnostics) {
                if (diagnostic.Severity == OfficeDiagnosticSeverity.Warning
                    || diagnostic.Severity == OfficeDiagnosticSeverity.Error) {
                    findings.Add(new PptWriteFinding(PptFeature.UnknownRecordsAndStreams,
                        "ppt-write-import-loss",
                        $"Imported legacy content was not fully projected: {diagnostic.Code}."));
                }
            }
            return new PptWritePreflightReport(findings);
        }

        // Objects that were not edited stay in the file as they were, which needs no confirmation.
        private static string? FindEditedEmbeddedObject(LegacyPptPackageView view, PowerPointDocument presentation) {
            LegacyPptProjectionMap? projectionMap = presentation.LegacyPptProjectionMap;
            if (projectionMap == null || !presentation.LegacyPptHasEmbeddedOleContent) return null;
            int slideNumber = 0;
            foreach (PowerPointSlide slide in presentation.Slides) {
                slideNumber++;
                if (!projectionMap.TryGetSlide(slide, out LegacyPptSlideProjection? slideProjection)
                    || slideProjection == null
                    || slideProjection.Shapes.All(shape => shape.OleObject == null)) continue;
                LegacyPptPartView slidePart = view.Part(slide.PartRef.Name);
                foreach (OfficeXmlNode frame in slidePart.Root.Descendants(LegacyPptXml.P, "graphicFrame")) {
                    OfficeXmlNode properties = frame.Child(LegacyPptXml.P, "nvGraphicFramePr").Child(LegacyPptXml.P, "cNvPr");
                    uint? id = properties.UInt("id");
                    if (id == null || !slideProjection.TryGetShape(id.Value, out LegacyPptShapeProjection? shape)
                        || shape?.OleObject == null) continue;
                    if (!shape.OleObject.TryGetChange(slidePart, frame, out LegacyPptOleObjectEdit? edit)
                        || edit != null) return $"\"{properties.Attribute("name")}\" on slide {slideNumber}";
                }
            }
            return null;
        }

        private static void AddPreservedActiveContentFindings(
            LegacyPptPackageView view, PowerPointDocument presentation,
            ICollection<PptWriteFinding> findings) {
            if (presentation.LegacyPptWillPreserveVbaContent) {
                findings.Add(new PptWriteFinding(
                    PptFeature.VbaProjects,
                    "ppt-write-preserved-vba",
                    "The edited binary presentation will preserve an imported VBA project. Set LossPolicy to Report only when retaining that active content is intentional."));
            }
            if (FindEditedEmbeddedObject(view, presentation) is { } editedObject) {
                findings.Add(new PptWriteFinding(
                    PptFeature.EmbeddedOle,
                    "ppt-write-preserved-ole",
                    $"The data or display settings of the embedded object {editedObject} were changed. Set LossPolicy to Report only when writing that active content is intentional."));
            }
            if (presentation.LegacyPptHasLinkedOleContent) {
                findings.Add(new PptWriteFinding(
                    PptFeature.LinkedOle,
                    "ppt-write-preserved-linked-ole",
                    "The edited binary presentation will preserve imported linked OLE content. Set LossPolicy to Report only when retaining that external content is intentional."));
            }
            if (presentation.LegacyPptHasActiveXContent) {
                findings.Add(new PptWriteFinding(
                    PptFeature.ActiveX,
                    "ppt-write-preserved-activex",
                    "The edited binary presentation will preserve imported ActiveX content. Set LossPolicy to Report only when retaining that active content is intentional."));
            }
            if (presentation.LegacyPptWillPreserveRunProgramContent) {
                findings.Add(new PptWriteFinding(
                    PptFeature.Actions,
                    "ppt-write-preserved-run-program",
                    "The edited binary presentation will preserve a run-program action. Set LossPolicy to Report only when retaining that active action is intentional."));
            }
            if (presentation.LegacyPptWillPreserveExternalHyperlinkContent) {
                findings.Add(new PptWriteFinding(
                    PptFeature.Hyperlinks,
                    "ppt-write-preserved-external-link",
                    "The edited binary presentation will preserve an external hyperlink. Set LossPolicy to Report only when retaining that external target is intentional."));
            }
            if (presentation.LegacyPptHasExternalMediaContent) {
                findings.Add(new PptWriteFinding(
                    PptFeature.LinkedMedia,
                    "ppt-write-preserved-external-media",
                    "The edited binary presentation will preserve externally linked media. Set LossPolicy to Report only when retaining that external target is intentional."));
            }
        }

        internal static bool CanWriteSlideLosslessly(PowerPointSlide slide) {
            ArgumentNullException.ThrowIfNull(slide);
            if (LegacyPptWriter.ShouldWriteNotesPage(slide, out _)) return false;
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(
                slide.OwnerDocument ?? throw new InvalidOperationException(
                    "The slide does not belong to a presentation."));
            OfficeXmlNode slideRoot = view.Part(slide.PartRef.Name).Root;
            bool animationsSupported = slideRoot.Child(LegacyPptXml.P, "timing").IsNone
                || LegacyPptWriter.TryReadClassicAnimations(view, new[] { slide },
                    new LegacyPptWriter.LegacyPptWriterSoundCatalog(),
                    out _, out _);
            if (!LegacyPptWriter.TryReadTransition(view, slide, out _, out _)
                || !animationsSupported
                || !LegacyPptWriter.TryReadBackground(slide, out _, out _)) {
                return false;
            }
            if (!LegacyPptWriter.TryReadInteractions(view, new[] { slide },
                    new LegacyPptWriter.LegacyPptWriterSoundCatalog(),
                    out _, out _)) return false;
            IReadOnlyList<PowerPointShape> shapes = LegacyPptWriter
                .ReadSlideShapesForWrite(slide, out string? layoutShapeReason);
            if (layoutShapeReason != null) return false;
            shapes = LegacyPptWriter.FlattenShapeTreeForWrite(shapes,
                out string? groupShapeReason);
            if (groupShapeReason != null) return false;
            LegacyPptWriter.LegacyPptWriterFontCatalog fonts =
                LegacyPptWriter.CreateFontCatalogForWrite(view);
            if (slide.OwnerDocument == null
                || !LegacyPptWriter.TryReadPictureBulletCatalog(view,
                    slide.OwnerDocument, out LegacyPptWriter
                        .LegacyPptWriterPictureBulletCatalog pictureBullets,
                    out _)) return false;
            foreach (PowerPointShape shape in shapes) {
                if (!IsSupportedShape(shape) || HasUnsupportedVisualStyle(shape)
                    || !LegacyPptWriter.TryReadShapeMetadataForWrite(shape,
                        out _, out _)
                    || LegacyPptWriter.IsLayoutShape(shape)
                    && HasUnsupportedMasterInteraction(shape)
                    || !LegacyPptWriter.TryReadPlaceholderForWrite(shape,
                        LegacyPptWriter.LegacyPptWriterShapeContext.Slide,
                        out _, out _)) return false;
                if (shape is PowerPointTextBox textBox
                    && !LegacyPptWriter.TryReadTextBoxForWrite(textBox,
                        fonts, pictureBullets, out _)) return false;
                if (shape is PowerPointTable table
                    && !LegacyPptWriter.TryReadTableForWrite(table,
                        fonts, pictureBullets, out _)) return false;
            }
            return true;
        }

        private static bool IsSupportedShape(PowerPointShape shape,
            bool includeOleObjects = false,
            bool includeMedia = false,
            bool includePictures = false,
            bool includeCharts = false,
            bool includeSmartArt = false) => shape is PowerPointTextBox
            || shape is PowerPointTable
            || includeMedia && shape is PowerPointMedia
            || includePictures && shape is PowerPointImage
            || includeCharts && shape is PowerPointChart
            || includeSmartArt && shape is PowerPointSmartArt
            || includeOleObjects && shape is PowerPointEmbeddedObject
            || shape is PowerPointGroupShape group
            && LegacyPptWriter.TryReadGroupForWrite(group,
                out _, out _)
            || shape is PowerPointConnector connector
            && LegacyPptWriter.TryReadOfficeArtShapeType(connector,
                requireConnector: true, out _, out _)
            || shape is PowerPointAutoShape autoShape
            && LegacyPptWriter.TryReadOfficeArtShapeType(autoShape,
                requireConnector: false, out _, out _);

        private static bool HasUnsupportedRichNotes(LegacyPptPackageView view,
            PowerPointSlide slide) {
            OfficeXmlNode tree = view.Part(slide.PartRef.Name).NotesSlide.Root
                .Child(LegacyPptXml.P, "cSld").Child(LegacyPptXml.P, "spTree");
            if (tree.IsNone) return false;
            int bodyPlaceholderCount = 0;
            foreach (OfficeXmlNode child in tree.Children()) {
                if (child.Is(LegacyPptXml.P, "nvGrpSpPr")
                    || child.Is(LegacyPptXml.P, "grpSpPr")) continue;
                if (!child.Is(LegacyPptXml.P, "sp")) return true;
                OfficeXmlNode placeholder = child.Child(LegacyPptXml.P, "nvSpPr")
                    .Child(LegacyPptXml.P, "nvPr").Child(LegacyPptXml.P, "ph");
                if (placeholder.IsNone || placeholder.Attribute("type") != "body") return true;
                bodyPlaceholderCount++;
            }
            return bodyPlaceholderCount > 1;
        }

        private static void AddMasterShapeFindings(
            ICollection<PptWriteFinding> findings,
            IReadOnlyList<PowerPointShape> shapes, string ownerName,
            LegacyPptWriter.LegacyPptWriterShapeContext shapeContext,
            LegacyPptWriter.LegacyPptWriterFontCatalog fonts,
            LegacyPptWriter.LegacyPptWriterPictureBulletCatalog
                pictureBullets) {
            shapes = LegacyPptWriter.FlattenShapeTreeForWrite(shapes,
                out string? groupReason);
            if (groupReason != null) {
                findings.Add(new PptWriteFinding(
                    PptFeature.Groups,
                    "ppt-write-master-group", $"{ownerName}: {groupReason}"));
            }
            for (int shapeIndex = 0; shapeIndex < shapes.Count; shapeIndex++) {
                PowerPointShape shape = shapes[shapeIndex];
                string location = $"{ownerName}, shape {shapeIndex}";
                if (!LegacyPptWriter.TryReadPlaceholderForWrite(shape,
                        shapeContext, out _, out string? placeholderReason)) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Placeholders,
                        "ppt-write-master-placeholder",
                        $"{location}: {placeholderReason}"));
                }
                if (!LegacyPptWriter.IsSupportedMasterShape(shape)) {
                    findings.Add(new PptWriteFinding(
                        MapShapeFeature(shape), "ppt-write-master-shape",
                        $"{location}: {shape.ShapeContentType} content is outside the native writer's supported master-shape subset."));
                    continue;
                }
                if (HasUnsupportedVisualStyle(shape)
                    || HasUnsupportedMasterInteraction(shape)) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.ShapeStyles,
                        "ppt-write-master-shape-style",
                        $"{location}: visual styling or interactive content is not encoded on binary masters."));
                }
                if (!LegacyPptWriter.TryReadShapeMetadataForWrite(shape,
                        out _, out string? metadataReason)) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.AccessibilityMetadata,
                        "ppt-write-master-accessibility-metadata",
                        $"{location}: {metadataReason}"));
                }
                if (shape is PowerPointTextBox textBox
                    && !LegacyPptWriter.TryReadTextBoxForWrite(textBox,
                        fonts, pictureBullets,
                        out string? textReason)) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.RichText,
                        "ppt-write-master-rich-text",
                        $"{location}: {textReason}"));
                } else if (shape is PowerPointTable table
                    && !LegacyPptWriter.TryReadTableForWrite(table, fonts,
                        pictureBullets, out string? tableReason)) {
                    findings.Add(new PptWriteFinding(
                        PptFeature.Tables,
                        "ppt-write-master-table",
                        $"{location}: {tableReason ?? "The DrawingML table cannot be encoded as a native binary PowerPoint table."}"));
                }
            }
        }

        private static PptFeature MapShapeFeature(PowerPointShape shape) {
            switch (shape.ShapeContentType) {
                case PowerPointShapeContentType.Picture: return PptFeature.RasterPictures;
                case PowerPointShapeContentType.Table: return PptFeature.Tables;
                case PowerPointShapeContentType.Chart: return PptFeature.Charts;
                case PowerPointShapeContentType.Group: return PptFeature.Groups;
                case PowerPointShapeContentType.Media:
                    return shape is PowerPointMedia {
                        Kind: PowerPointMediaKind.Video
                    }
                        ? PptFeature.EmbeddedVideo
                        : PptFeature.Media;
                case PowerPointShapeContentType.SmartArt: return PptFeature.SmartArt;
                case PowerPointShapeContentType.OleObject: return PptFeature.EmbeddedOle;
                case PowerPointShapeContentType.Connector: return PptFeature.Connectors;
                case PowerPointShapeContentType.AutoShape: return PptFeature.AutoShapes;
                case PowerPointShapeContentType.TextBox: return PptFeature.RichText;
                default: return PptFeature.UnknownRecordsAndStreams;
            }
        }

        private static bool HasUnsupportedVisualStyle(PowerPointShape shape) =>
            !LegacyPptWriter.TryReadShapeTransform(shape, out _, out _)
            || !LegacyPptWriter.TryReadShapeVisualStyle(shape, out _, out _)
            || shape is PowerPointTextBox textBox
                && !LegacyPptWriter.TryReadTextFrameForWrite(textBox,
                    out _, out _)
            || HasDescendant(shape.XmlElement, LegacyPptXml.A, "effectDag");

        private static bool HasUnsupportedMasterInteraction(
            PowerPointShape shape) =>
            HasDescendant(shape.XmlElement, LegacyPptXml.A, "hlinkClick")
            || HasDescendant(shape.XmlElement, LegacyPptXml.A, "hlinkHover")
            || HasDescendant(shape.XmlElement, LegacyPptXml.A, "hlinkMouseOver");

        internal static void ThrowIfBlocked(PptWritePreflightReport report, PowerPointSaveOptions? options) {
            if (!report.HasLoss || options?.ConversionLossPolicy == OfficeConversionLossPolicy.Allow) return;
            string details = string.Join("; ", report.Findings.Take(8));
            var refused = new OfficeSaveReport("PowerPoint");
            refused.Add(report.Diagnostics);
            throw refused.Refused(
                "Native PPT/POT/PPS saving is blocked because known content cannot be encoded without loss. "
                + details + " Set PowerPointSaveOptions.LossPolicy to Report only when that loss is intentional.");
        }
    }
}
