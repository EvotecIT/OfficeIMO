using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenDocument;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint.OpenDocument;

/// <summary>Explicit conversions between OfficeIMO PowerPoint and native OpenDocument presentation models.</summary>
public static partial class PowerPointOdpConverterExtensions {
    private const int MaximumOdpSlideNameLength = 128;
    internal static OdfConversionResult<OdpDocument> ConvertToOdpWithEvidence(this PowerPointDocument source,
        PowerPointOdpExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.PowerPoint, () => ConvertToOdpWithEvidenceCore(source, options));

    private static OdfConversionResult<OdpDocument> ConvertToOdpWithEvidenceCore(PowerPointDocument source, PowerPointOdpExportOptions? options) {
        ArgumentNullException.ThrowIfNull(source);
        PowerPointOdpSettings effective = PowerPointOdpSettings.From(PowerPointOdpExportOptions.CreateEffective(options));
        OdpDocument target = OdpDocument.Create();
        var report = new OdfConversionReport("PPTX", "ODP");
        CopyPowerPointMetadata(source, target, report);
        target.PageWidth = source.SlideSize.Width;
        target.PageHeight = source.SlideSize.Height;

        int textBoxes = 0, pictures = 0, tables = 0, autoShapes = 0;
        int notes = 0, transitions = 0, backgrounds = 0, unsupportedBackgrounds = 0, unsupportedShapes = 0, unsupportedPictures = 0;
        int transformedShapes = 0, skippedBasicFormatting = 0, skippedNotes = 0;
        int unsupportedImageCrop = 0;
        int simplifiedComments = 0;
        int mediaFrames = 0, mediaPlayback = 0, groups = 0, diagrams = 0, charts = 0, graphicTexts = 0, inheritedShapes = 0, comments = 0, approximatedComments = 0;
        int mappedPlaceholderRoles = 0, unsupportedPlaceholderRoles = 0;
        int mappedMasters = 0, mappedLayouts = 0, mappedMasterBackgrounds = 0, approximatedMasterLayouts = 0;
        var masterNames = new Dictionary<(PowerPointPartRef Master, string Shapes), string>();
        var layoutNames = new Dictionary<PowerPointPartRef, string>();
        var solidMasters = new HashSet<PowerPointPartRef>();
        var usedSlideNames = new HashSet<string>(StringComparer.Ordinal);
        int renamedSlides = 0;
        PowerPointPartRef[] slideParts = source.Slides.Select(slide => slide.PartRef).ToArray();
        PowerPointPartRef sourcePresentation = source.PresentationPartRef;
        unsupportedPlaceholderRoles += CountUnmappedPowerPointNonTextPlaceholders(slideParts);
        int unsupportedPlaceholderMetadata = CountUnmappedPowerPointTextPlaceholderMetadata(slideParts);
        int unsupportedShapeAppearance = CountUnmappedPowerPointShapeAppearance(slideParts);
        int unsupportedShapeLocks = CountUnmappedPowerPointShapeLocks(slideParts);
        int unsupportedTextColors = CountUnmappedPowerPointTextColors(slideParts);
        int unsupportedTextTypography = CountUnmappedPowerPointTextTypography(slideParts);
        int unsupportedEmbeddedFonts = CountUnmappedPowerPointEmbeddedFonts(sourcePresentation);
        int unsupportedThemes = CountUnmappedPowerPointThemes(sourcePresentation);
        int unsupportedShapeAccessibility = CountUnmappedPowerPointShapeAccessibility(slideParts);
        int unsupportedShapeHyperlinks = CountUnmappedPowerPointShapeClicks(slideParts);
        int unsupportedTableAppearance = CountUnmappedPowerPointTableAppearance(slideParts);
        int unsupportedTextGeometry = CountUnmappedPowerPointTextGeometry(slideParts);
        int unsupportedParagraphLayout = CountUnmappedPowerPointParagraphLayout(slideParts);
        int approximatedTransitions = 0, unsupportedTransitionTiming = 0;
        var targetSlideNames = new string[source.Slides.Count];
        // The solid color behind the slide that is being written, its own or that of its master.
        OfficeColor? shownBackground = null;
        for (int slideIndex = 0; slideIndex < source.Slides.Count; slideIndex++) {
            PowerPointSlide sourceSlide = source.Slides[slideIndex];
            string? authoredSlideName = sourceSlide.Name;
            bool normalizedAuthoredName = authoredSlideName != null && string.IsNullOrWhiteSpace(authoredSlideName);
            bool shortenedAuthoredName = authoredSlideName?.Length > MaximumOdpSlideNameLength;
            if (normalizedAuthoredName || shortenedAuthoredName) renamedSlides++;
            string requestedSlideName = !normalizedAuthoredName && !shortenedAuthoredName && authoredSlideName != null ? authoredSlideName :
                "Slide" + (slideIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            string targetSlideName = requestedSlideName;
            if (!usedSlideNames.Add(targetSlideName)) {
                int suffix = 2;
                do {
                    targetSlideName = requestedSlideName + "_" +
                        suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    suffix++;
                } while (!usedSlideNames.Add(targetSlideName));
                if (authoredSlideName != null && !normalizedAuthoredName && !shortenedAuthoredName) renamedSlides++;
            }
            targetSlideNames[slideIndex] = targetSlideName;
        }
        var textState = new PowerPointToOdpTextConversionState {
            Document = target, SlideNames = targetSlideNames, FirstSlideNumber = source.PresentationPartRef.Root.Int32Attribute("firstSlideNum") ?? 1
        };
        OdpAnimationWriter? animationWriter = null;
        int animatedParagraphs = 0, animations = 0, approximatedAnimations = 0, unsupportedAnimations = 0;
        void Finish(PowerPointShape shape, OdpShape converted, bool hidden, bool formatted = true) {
            animationWriter?.Add(shape, converted);
            if (formatted && !CopyShapeAppearance(shape, converted, effective)) unsupportedShapeAppearance++;
            if (converted is not OdpLine && CanTurnOdpShape(shape)) TurnOdpShape(converted, shape.Rotation ?? 0D);
            if (hidden || shape.Hidden) converted.Hidden = true;
            string? description = shape.AltText;
            if (shape is PowerPointChart && converted is OdpImage) {
                // The picture shows the words of the chart, and its description keeps them readable.
                IEnumerable<string> words = PowerPointGraphicText.Read(shape)?.Lines ?? Array.Empty<string>();
                description = string.Join("\n", new[] { description }.Concat(words).Where(static line => !string.IsNullOrWhiteSpace(line)));
            }
            WriteOdpDescription(converted, shape.AltTextTitle, description);
        }

        int groupDepth = 0;
        // ODP groups have no visibility of their own, so the members of a hidden group are hidden one by one.
        void ConvertGroup(PowerPointSlide sourceSlide, OdpSlide targetSlide, PowerPointShape group, IEnumerable<PowerPointShape> members, bool hidden) {
            if (groupDepth >= PowerPointSlideReader.MaxGroupDepth) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.PowerPoint, "MaxGroupDepth", PowerPointSlideReader.MaxGroupDepth,
                    message: "The grouped-shape nesting depth exceeds the configured limit.");
            }
            int shapesBefore = targetSlide.Element.Elements().Count();
            groupDepth++;
            ConvertShapes(sourceSlide, targetSlide, members, hidden || group.Hidden, inGroup: true);
            groupDepth--;
            XElement[] converted = targetSlide.Element.Elements().Skip(shapesBefore).ToArray();
            if (converted.Length == 0) return;
            OdpGroup target = targetSlide.AddGroup(group.Name);
            foreach (XElement element in converted) {
                element.Remove();
                target.Element.Add(element);
            }
            WriteOdpDescription(target, group.AltTextTitle, group.AltText);
            if (group is PowerPointGroupShape) groups++;
        }

        void ConvertShapes(PowerPointSlide sourceSlide, OdpSlide targetSlide, IEnumerable<PowerPointShape> shapes, bool hidden = false, bool inGroup = false) {
            foreach (PowerPointShape shape in shapes) {
                OfficeRect bounds = ReadSlideBounds(shape, inGroup);
                if (shape is PowerPointGroupShape group) {
                    ConvertGroup(sourceSlide, targetSlide, group, sourceSlide.GetGroupChildren(group, shown: true), hidden);
                } else if (shape is PowerPointSmartArt smartArt && smartArt.TryCreateCachedDrawing(out PowerPointGroupShape diagram, out _)) {
                    if (inGroup) PlaceDiagram(diagram, bounds);
                    ConvertGroup(sourceSlide, targetSlide, smartArt, sourceSlide.GetGroupChildren(diagram, shown: true), hidden);
                    diagrams++;
                } else if (shape is PowerPointChart chart && effective.IncludeImages && TryRenderChart(chart, bounds, out byte[] chartImage)) {
                    OdpImage converted = targetSlide.AddImage(chartImage, bounds, new OdfImageOptions { FileName = "chart.png", Name = chart.Name });
                    Finish(chart, converted, hidden, formatted: false);
                    charts++;
                } else if (shape is PowerPointChart or PowerPointSmartArt && PowerPointGraphicText.Read(shape)?.Lines.ToArray() is { Length: > 0 } words) {
                    OdpTextBox converted = targetSlide.AddTextBox(bounds, string.Join("\n", words), shape.Name);
                    Finish(shape, converted, hidden, formatted: false);
                    graphicTexts++;
                } else if (shape is PowerPointTextBox textBox) {
                    string? presentationClass = GetOdpPresentationClass(sourceSlide, textBox);
                    // Only a frame can be a placeholder.
                    bool exact = true;
                    OdpShape converted = (presentationClass == null ? AddOdpOutline(textBox, targetSlide, bounds, out exact) : null) ?? targetSlide.AddTextBox(bounds, null, textBox.Name);
                    if (!exact) transformedShapes++;
                    if (presentationClass != null) {
                        ((OdpTextBox)converted).PresentationClass = presentationClass;
                        mappedPlaceholderRoles++;
                    } else if (textBox.IsPlaceholder) {
                        unsupportedPlaceholderRoles++;
                    }
                    Finish(textBox, converted, hidden);
                    CopyPowerPointParagraphsToOdp(textBox.Paragraphs,
                        () => AddOdpShapeParagraph(converted), effective, textState,
                        // Light text needs the fill or background that it was written for.
                        (run, paragraph) => PowerPointEffectiveRunStyleResolver.ResolveTextColorForExport(run, paragraph, textBox) is { } color &&
                            (!IsLight(color) || HasOdpFill(converted) || shownBackground is { } background && !IsLight(background)) ? color : null,
                        textBox: textBox, placeholder: presentationClass != null);
                    textBoxes++;
                } else if (shape is PowerPointImage picture) {
                    if (!effective.IncludeImages) { unsupportedPictures++; continue; }
                    try {
                        byte[] imageBytes = picture.ToBytes();
                        string imageFileName = FileNameForContentType(picture.ContentType);
                        if (!target.ImageChecks.TryResolveFileName(imageBytes, imageFileName, out string storedFileName)) {
                            unsupportedPictures++;
                            continue;
                        }
                        OdpImage converted = targetSlide.AddImage(imageBytes, bounds, new OdfImageOptions { FileName = storedFileName, Name = picture.Name });
                        Finish(picture, converted, hidden);
                        if (picture.HorizontalFlip == true || picture.VerticalFlip == true)
                            converted.WriteImageMirror((picture.HorizontalFlip == true ? OdfImageMirror.Horizontal : 0) | (picture.VerticalFlip == true ? OdfImageMirror.Vertical : 0));
                        unsupportedImageCrop += ApplyPowerPointCrop(picture, imageBytes, storedFileName, converted);
                        pictures++;
                    } catch (Exception exception) when (exception is InvalidOperationException || exception is NotSupportedException) {
                        unsupportedPictures++;
                    }
                } else if (shape is PowerPointTable table) {
                    int rowCount = Math.Max(1, table.RowCount);
                    if (rowCount > effective.MaxTableRows) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableRows", effective.MaxTableRows, message: $"PowerPoint table rows ({rowCount}) exceed the configured conversion limit ({effective.MaxTableRows}).");
                    }
                    int columnCount = Math.Max(1, table.ColumnCount);
                    if (columnCount > effective.MaxTableColumns) {
                        throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableColumns", effective.MaxTableColumns, message: $"PowerPoint table columns ({columnCount}) exceed the configured conversion limit ({effective.MaxTableColumns}).");
                    }
                    OdpTable converted = targetSlide.AddTable(bounds, rowCount, columnCount, table.Name);
                    Finish(table, converted, hidden);
                    if (table.ColumnCount == columnCount)
                        converted.SetSizes(table.Columns.Select(static column => (OfficeLength?)column.Width).ToList(), table.Rows.Select(static row => (OfficeLength?)row.Height).ToList());
                    OfficeXmlNode tableStyle = PowerPointSlideImageRenderer.ResolveTableStyleElement(table);
                    var cellStyles = new Dictionary<string, string>(StringComparer.Ordinal);
                    var merges = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
                    var linesAbove = new Dictionary<(int Row, int Column), OfficeBorderSide?>();
                    foreach ((int row, int column, PowerPointTableCell cell) in table.EnumerateStoredCells()) {
                        if (cell.IsMergedCell) continue;
                        OdpTableCell targetCell = converted.Cell(row, column);
                        // A damaged file can state spans far beyond the table.
                        int rowSpan = Math.Min(rowCount - row, Math.Max(1, cell.Merge.rows)), columnSpan = Math.Min(columnCount - column, Math.Max(1, cell.Merge.columns));
                        OfficeColor? cellFill = null;
                        if (effective.IncludeBasicFormatting) {
                            cellFill = PowerPointSlideImageRenderer.FindTableCellFillColorForExport(table, cell, row, column, tableStyle);
                            OfficeBorderBox borders = PowerPointSlideImageRenderer.ResolveTableCellBordersForExport(table, cell, row, column, tableStyle);
                            for (int below = column; below < column + columnSpan; below++) linesAbove[(row + rowSpan, below)] = borders.Bottom;
                            OfficeBorderSide? top = borders.Top;
                            // Where a style gives the cell above a wider line, such as the one under a header row, that one shows.
                            if (linesAbove.TryGetValue((row, column), out OfficeBorderSide? above) && above is { IsVisible: true } wider && top is { IsVisible: true } own &&
                                wider.Width.ToPoints() > own.Width.ToPoints() && cell.Element.Child(Drawing, "tcPr").Child(Drawing, "lnT").IsNone) top = above;
                            // A cell that says nothing takes the look that the program gives new tables.
                            targetCell.SetAppearance(cellFill ?? OfficeColor.Transparent, new[] { borders.Left, top, borders.Right, borders.Bottom }, cellStyles,
                                new[] { cell.PaddingLeft, cell.PaddingTop, cell.PaddingRight, cell.PaddingBottom });
                        }
                        CopyPowerPointTableCellToOdp(cell, targetCell, effective, textState,
                            (run, _) => PowerPointSlideImageRenderer.FindTableCellTextColorForExport(table, run, row, column, tableStyle) is { } color &&
                                (!IsLight(color) || cellFill is { A: > 0 } || shownBackground is { } background && !IsLight(background)) ? color : null,
                            PowerPointSlideImageRenderer.ResolveTableCellTextStyleElements(table, row, column, tableStyle)
                                .Select(static style => style.Attribute("b")).FirstOrDefault(static bold => bold is "on" or "off") == "on");
                        if (cell.IsMergeAnchor) merges.Add((row, column, rowSpan, columnSpan));
                    }
                    foreach (var merge in merges) converted.MergeCells(merge.Row, merge.Column, merge.RowSpan, merge.ColumnSpan);
                    tables++;
                } else if (shape is PowerPointAutoShape or PowerPointConnector) {
                    OdpShape converted = AddOdpOutline(shape, targetSlide, bounds, out bool exact) ?? targetSlide.AddRectangle(bounds, shape.Name);
                    Finish(shape, converted, hidden);
                    autoShapes++;
                    // A connector keeps its route, but it no longer follows the shapes it joins.
                    if (!exact || shape is PowerPointConnector && shape.XmlElement.Child(Presentation, "nvCxnSpPr").Child(Presentation, "cNvCxnSpPr") is var ends &&
                        (ends.Child(Drawing, "stCxn").Exists || ends.Child(Drawing, "endCxn").Exists)) transformedShapes++;
                } else if (shape is PowerPointMedia media) {
                    if (AddOdpMedia(target, media, targetSlide, bounds, effective.IncludeImages, out bool exactPlayback, out bool lostPicture) is not { } converted) { unsupportedShapes++; continue; }
                    Finish(media, converted, hidden, formatted: false);
                    mediaFrames++;
                    if (!exactPlayback) mediaPlayback++;
                    if (lostPicture) unsupportedPictures++;
                } else {
                    unsupportedShapes++;
                }
                if (!effective.IncludeBasicFormatting && HasBasicFormatting(shape)) skippedBasicFormatting++;
                if (shape.Rotation is not (null or 0D) && !CanTurnOdpShape(shape) ||
                    shape is not (PowerPointTextBox or PowerPointAutoShape or PowerPointConnector or PowerPointImage) && (shape.HorizontalFlip == true || shape.VerticalFlip == true)) transformedShapes++;
            }
        }

        for (int slideIndex = 0; slideIndex < source.Slides.Count; slideIndex++) {
            PowerPointSlide sourceSlide = source.Slides[slideIndex];
            OdpSlide targetSlide = target.AddSlide(targetSlideNames[slideIndex]);
            targetSlide.Hidden = sourceSlide.Hidden;
            (OdpMasterPage Page, PowerPointShape[] Shapes)? inherited = null;
            bool inheritsMasterBackground = MapPowerPointMasterAndLayout(sourceSlide, slideParts[slideIndex],
                target, targetSlide,
                masterNames, layoutNames, solidMasters,
                ref mappedMasters, ref mappedLayouts, ref mappedMasterBackgrounds, ref approximatedMasterLayouts,
                out bool suppressInheritedBackground, shapes => inherited = shapes);
            if (!inheritsMasterBackground) MapBackground(sourceSlide, targetSlide, ref backgrounds, ref unsupportedBackgrounds);
            if (HasPowerPointDynamicSlideBackground(slideParts[slideIndex]))
                unsupportedBackgrounds++;
            if (suppressInheritedBackground && !targetSlide.BackgroundColor.HasValue)
                targetSlide.SuppressInheritedBackground();
            textState.Slide = sourceSlide.PartRef;
            shownBackground = inheritsMasterBackground ? sourceSlide.GetBackgroundColors().Color : targetSlide.BackgroundColor;
            TransitionOutcome transition = MapTransition(sourceSlide, targetSlide);
            if (transition.Approximated) approximatedTransitions++;
            else if (transition.Mapped) transitions++;
            if (transition.TimingLost) unsupportedTransitionTiming++;

            // What slides show of their layout and master is on the master page. Slides that show other parts of them have one of their own.
            if (inherited is { } artwork) {
                int shapesBefore = artwork.Page.Element.Elements().Count();
                ConvertShapes(sourceSlide, new OdpSlide(target, artwork.Page.Element), artwork.Shapes, inGroup: true);
                inheritedShapes += artwork.Page.Element.Elements().Count() - shapesBefore;
                target.MarkPartDirty("styles.xml");
            }
            animationWriter = new OdpAnimationWriter(target, targetSlide, () => "animatedParagraph" + (++animatedParagraphs).ToString(CultureInfo.InvariantCulture));
            ConvertShapes(sourceSlide, targetSlide, sourceSlide.ShownTopLevelShapes);
            AnimationOutcome animated = animationWriter.Write(sourceSlide);
            animations += animated.Converted;
            approximatedAnimations += animated.Approximated;
            unsupportedAnimations += animated.Lost;
            comments += WriteOdpComments(sourceSlide, targetSlide, ref approximatedComments, () => simplifiedComments++);

            if (effective.IncludeSpeakerNotes && sourceSlide.HasSpeakerNotes) {
                IReadOnlyList<PowerPointParagraph> noteParagraphs = sourceSlide.Notes.Paragraphs;
                if (noteParagraphs.Any(paragraph => paragraph.Text.Length > 0
                    || paragraph.ShownInlineNodes.Any(node =>
                        node.Kind != PowerPointParagraphInlineKind.Run || node.Text.Length > 0))) {
                    OdpNotes convertedNotes = targetSlide.GetOrCreateSpeakerNotes();
                    CopyPowerPointParagraphsToOdp(noteParagraphs,
                        () => convertedNotes.AddParagraph(), effective, textState);
                    notes++;
                }
            } else if (!effective.IncludeSpeakerNotes && sourceSlide.HasSpeakerNotes) {
                skippedNotes++;
            }
        }

        approximatedMasterLayouts += CountUnmappedUnusedPowerPointMastersAndLayouts(
            sourcePresentation, new HashSet<PowerPointPartRef>(masterNames.Keys.Select(static key => key.Master)), layoutNames);

        AddConverted(report, "slides", source.Slides.Count);
        AddConverted(report, "text-boxes", textBoxes);
        AddConverted(report, "paragraphs", textState.Paragraphs);
        AddConverted(report, "text-runs", textState.TextRuns);
        AddConverted(report, "line-breaks", textState.LineBreaks);
        AddConverted(report, "images", pictures);
        AddConverted(report, "tables", tables);
        AddConverted(report, "media", mediaFrames);
        AddUnsupported(report, "media-playback", mediaPlayback, "ODP stores no volume, trimming, fading, full screen or hiding for sounds and videos.");
        AddConverted(report, "animations", animations);
        AddApproximated(report, "animation-timing", approximatedAnimations, "Animations that start with or after an event other than a click, or end early, run at another time in ODP.");
        AddUnsupported(report, "animations", unsupportedAnimations, "Sounds and after-effects of animations, and animations that ODP has no name for, were not transferred.");
        AddConverted(report, "basic-shapes", autoShapes);
        AddConverted(report, "speaker-notes", notes);
        AddConverted(report, "master-associations", mappedMasters);
        AddConverted(report, "layout-associations", mappedLayouts);
        AddConverted(report, "master-backgrounds", mappedMasterBackgrounds);
        AddConverted(report, "placeholder-roles", mappedPlaceholderRoles);
        AddUnsupported(report, "placeholder-roles", unsupportedPlaceholderRoles,
            "This PowerPoint placeholder role has no matching ODP presentation class.");
        AddUnsupported(report, "placeholder-metadata", unsupportedPlaceholderMetadata,
            "PowerPoint text placeholder index, size, orientation, custom prompt, and extension metadata were not transferred to ODP.");
        AddConverted(report, "solid-backgrounds", backgrounds);
        AddUnsupported(report, "slide-backgrounds", unsupportedBackgrounds, "Image, gradient, theme, and unsupported backgrounds are not translated.");
        AddConverted(report, "slide-transitions", transitions);
        AddApproximated(report, "slide-transitions", approximatedTransitions, "Transitions without an ODP counterpart became a similar one, and an exact length became slow, medium or fast.");
        AddUnsupported(report, "slide-transition-timing", unsupportedTransitionTiming,
            "Slides that do not advance on a click, and sounds of transitions, have no form in ODP that is written.");
        AddConverted(report, "text-lists", textState.ListParagraphs);
        AddApproximated(report, "text-lists", textState.ApproximatedLists, "Numbering schemes without an ODF form became ordinary numbers.");
        AddConverted(report, "paragraph-fields", textState.KeptFields);
        AddApproximated(report, "paragraph-fields", textState.Fields, "PowerPoint fields without an ODP counterpart, and slide numbers that do not start at one, keep their text but are no longer updated.");
        if (textState.Equations > 0) report.Add("equations", OdfConversionMappingStatus.Approximated,
            textState.Equations, "Equations are written as text on one line.");
        if (textState.ApproximatedAlignments > 0) report.Add("paragraph-alignments",
            OdfConversionMappingStatus.Approximated, textState.ApproximatedAlignments,
            "PowerPoint distributed and low-justification variants are represented as ODF justification.");
        if (textState.ApproximatedTextDecorations > 0) report.Add("text-decorations",
            OdfConversionMappingStatus.Approximated, textState.ApproximatedTextDecorations,
            "PowerPoint words-only and heavy underline variants are represented by the nearest ODF line pattern without their word or weight semantics.");
        int totalSkippedBasicFormatting = skippedBasicFormatting + textState.SkippedBasicFormatting;
        if (totalSkippedBasicFormatting > 0) report.Add("basic-formatting", OdfConversionMappingStatus.Skipped, totalSkippedBasicFormatting,
            "Common text, fill, and outline formatting was omitted because IncludeBasicFormatting is disabled.");
        if (skippedNotes > 0) report.Add("speaker-notes", OdfConversionMappingStatus.Skipped, skippedNotes,
            "Speaker notes were omitted because IncludeSpeakerNotes is disabled.");
        AddUnsupported(report, "shape-transforms", transformedShapes, "Shapes that could not keep their outline, lighter and darker parts of a fill, words turned over, and the attachment of connectors were simplified.");
        AddUnsupported(report, "hyperlink-tooltips", textState.UnsupportedHyperlinkTooltips,
            "PowerPoint hyperlink tooltips have no equivalent in the current ODP hyperlink surface and were omitted.");
        AddUnsupported(report, "shape-hyperlinks", unsupportedShapeHyperlinks,
            "PowerPoint shape-level click hyperlinks, including internal slide jumps, are not translated to ODP.");
        AddUnsupported(report, "shape-hover-interactions", CountUnmappedPowerPointShapeHover(slideParts),
            "PowerPoint shape-level mouse-over hyperlinks and actions are not translated to ODP.");
        AddUnsupported(report, "run-interactions", textState.UnsupportedRunInteractions,
            "PowerPoint run actions, mouse-over interactions, and action sounds outside ordinary click hyperlinks are not represented in ODP.");
        AddUnsupported(report, "images", unsupportedPictures, "Images that are disabled by options, not embedded, damaged or in a format unsupported by OpenDocument were skipped.");
        AddUnsupported(report, "shape-appearance", unsupportedImageCrop,
            "PowerPoint image crop with malformed, negative, or collapsed source offsets, vector content, or unavailable intrinsic dimensions was omitted; image bytes and frame bounds were retained.");
        AddConverted(report, "shape-groups", groups);
        AddApproximated(report, "charts", charts, "Charts are written as pictures, with their words in the description.");
        AddApproximated(report, "smartart", diagrams, "SmartArt diagrams are written as groups of ordinary shapes.");
        AddApproximated(report, "shape-text", graphicTexts, "Charts and SmartArt diagrams that cannot be drawn are written as text boxes with their words.");
        AddConverted(report, "master-shapes", inheritedShapes);
        AddApproximated(report, "annotation-paragraphs", simplifiedComments, "Excess line breaks in long comments were replaced with spaces.");
        AddConverted(report, "annotations", comments - approximatedComments);
        AddApproximated(report, "annotations", approximatedComments, "Replies to PowerPoint comments are written as separate ODP comments, and whether a comment is resolved is not written.");
        AddUnsupported(report, "shapes", unsupportedShapes, "Media, embedded objects, and other advanced drawing shapes are not translated.");
        AddUnsupported(report, "shape-appearance", unsupportedShapeAppearance,
            "Text frame settings, picture effects, and theme, image, gradient, transparency, dash, or shape effect styling outside direct solid RGB fill and outline were omitted.");
        AddUnsupported(report, "shape-locks", unsupportedShapeLocks,
            "PowerPoint shape, picture, connector, or graphic-frame editing restrictions were not transferred to ODP.");
        AddUnsupported(report, "text-colors", unsupportedTextColors,
            "Inherited, theme, system, transformed, and other unsupported run or highlight colors were not transferred to ODP.");
        AddUnsupported(report, "text-typography", unsupportedTextTypography,
            "PowerPoint run character spacing, kerning, exact baseline shifts, script-specific fonts, and unsupported direct run effects were not transferred to ODP.");
        AddUnsupported(report, "embedded-fonts", unsupportedEmbeddedFonts,
            "Embedded PowerPoint font payloads were not transferred to ODP.");
        AddUnsupported(report, "theme", unsupportedThemes,
            "Authored PowerPoint theme colors, fonts, and effects were not transferred to ODP.");
        AddUnsupported(report, "shape-accessibility", unsupportedShapeAccessibility,
            "Decorative markers, and titles and descriptions on notes pages, were not carried into ODP.");
        AddUnsupported(report, "shape-geometry", unsupportedTextGeometry,
            "Text-bearing nonrectangular or custom PowerPoint geometry was flattened to an ODP text frame.");
        AddUnsupported(report, "paragraph-layout", unsupportedParagraphLayout + textState.UnsupportedParagraphLayout,
            "PowerPoint line breaking and vertical letter alignment rules, text defaults of a level, tab stops in front of a hanging paragraph, or unreadable picture bullets were not transferred to ODP.");
        AddUnsupported(report, "table-appearance", unsupportedTableAppearance,
            "Table style, cell fill, borders, margins, alignment, or custom row and column sizing was not translated.");
        if (approximatedMasterLayouts > 0) report.Add("masters-layouts", OdfConversionMappingStatus.Approximated,
            approximatedMasterLayouts,
            "Master and layout links are retained, but inherited drawing content, placeholder geometry and indexes, and layout-specific formatting are not reconstructed.");
        AddUnsupported(report, "sections", source.GetSections().Count,
            "PowerPoint slide sections and their names are not represented in the current ODP presentation surface.");
        AddUnsupported(report, "notes-master", CountUnmappedPowerPointNotesMaster(sourcePresentation),
            "Authored notes-master appearance and placeholder geometry are not transferred to ODP.");
        AddUnsupported(report, "notes-slide-appearance", CountUnmappedPowerPointNotesSlides(slideParts),
            "Per-slide PowerPoint notes backgrounds, authored placeholder text, shape appearance and geometry, and master-shape display settings were not transferred to ODP.");
        AddUnsupported(report, "presentation-thumbnail", CountUnmappedPowerPointThumbnail(source),
            "The authored PowerPoint presentation thumbnail was not transferred to ODP.");
        AddUnsupported(report, "handout-master", CountUnmappedPowerPointHandoutMaster(sourcePresentation),
            "Authored handout-master content is not transferred to ODP.");
        AddUnsupported(report, "slide-show-settings", CountUnmappedPowerPointShowProperties(sourcePresentation),
            "PowerPoint slide-show playback settings are not transferred to ODP.");
        AddUnsupported(report, "presentation-properties", CountUnmappedPowerPointDocumentProperties(sourcePresentation),
            "PowerPoint print, web, publishing, and other presentation properties were not transferred to ODP.");
        AddUnsupported(report, "presentation-settings", CountUnmappedPowerPointRootSettings(sourcePresentation),
            "PowerPoint root presentation settings and custom notes size were not transferred to ODP.");
        AddUnsupported(report, "view-settings", CountUnmappedPowerPointViewProperties(sourcePresentation),
            "Authored PowerPoint view settings were not transferred to ODP.");
        if (renamedSlides > 0) report.Add("slide-names", OdfConversionMappingStatus.Approximated,
            renamedSlides, "PowerPoint permits duplicate slide names; ODP requires unique names, so colliding names were changed.");
        AddAdvancedPowerPointFindings(source.InspectFeatures(), report);
        return new OdfConversionResult<OdpDocument>(target, report).ApplyPolicy(effective.LossPolicy);
    }

    internal static OdfConversionResult<PowerPointDocument> ConvertToPowerPointWithEvidence(this OdpDocument source,
        OdpPowerPointExportOptions? options = null) =>
        OfficeInvalidFile.Convert(OfficeLimitOwners.OpenDocument, () => ConvertToPowerPointWithEvidenceCore(source, options));

    private static OdfConversionResult<PowerPointDocument> ConvertToPowerPointWithEvidenceCore(OdpDocument source, OdpPowerPointExportOptions? options) {
        ArgumentNullException.ThrowIfNull(source);
        PowerPointOdpSettings effective = PowerPointOdpSettings.From(OdpPowerPointExportOptions.CreateEffective(options));
        PowerPointDocument target = PowerPointDocument.CreateForImport();
        var report = new OdfConversionReport("ODP", "PPTX");
        CultureInfo textCaseCulture = OdfTextCultureResolver.Resolve(source.Properties.Language);
        CopyOdpMetadata(source, target, report);
        int unsupportedMeasurements = 0;
        (OdfLength slideWidth, OdfLength slideHeight) = source.ReadSlideSize();
        if (slideWidth.TryToPoints(out double pageWidth) & slideHeight.TryToPoints(out double pageHeight)
            && pageWidth > 0D && pageHeight > 0D) {
            target.SlideSize.Size(OfficeIMO.OfficeLength.Points(pageWidth),OfficeIMO.OfficeLength.Points(pageHeight));
        } else {
            unsupportedMeasurements++;
        }

        int textBoxes = 0, paragraphs = 0, textRuns = 0, hyperlinks = 0, externalHyperlinks = 0, pictures = 0, tables = 0, basicShapes = 0;
        int mediaFrames = 0, mediaPlayback = 0, approximatedTransitions = 0, animations = 0, approximatedAnimations = 0, unsupportedAnimations = 0;
        int notes = 0, transitions = 0, unsupportedTransitions = 0, unsupportedShapes = 0, unsupportedPictures = 0, transformedShapes = 0;
        int listParagraphs = 0, approximatedRuns = 0, unsupportedHyperlinks = 0, unsupportedHyperlinkBehaviors = 0;
        int skippedBasicFormatting = 0, skippedNotes = 0, noteContainers = 0, unsupportedNoteContent = 0;
        int mappedPlaceholderRoles = 0, unsupportedPlaceholderRoles = 0;
        int unsupportedSlideBackgrounds = 0;
        int shapeTexts = 0, masterTexts = 0, masterArtwork = 0, objectTexts = 0, comments = 0, shortenedComments = 0;
        var containers = new List<XElement>();
        IReadOnlyList<OdpSlide> slides = source.Slides;
        List<OdpShape>[] slideShapes = slides.Select(slide => ReadOdpShapes(source, slide.Element, containers)).ToArray();
        var masterText = new OdpMasterText(source);
        var masterLayouts = new Dictionary<string, PowerPointSlideLayout?>(StringComparer.Ordinal);
        var shownMasterShapes = new HashSet<XElement>();
        int masterShapes = 0;
        int unsupportedShapeAppearance = slideShapes.Sum(shapes => shapes.Count(shape =>
            HasUnmappedOdpShapeAppearance(source, shape)));
        int unsupportedImageCrop = 0;
        int unsupportedTableAppearance = slideShapes.Sum(shapes => shapes.OfType<OdpTable>()
            .Count(HasUnmappedOdpTableAppearance));
        int unsupportedShapeAccessibility = containers.Count(HasUnmappedOdpShapeAccessibility);
        int unsupportedTableVisibility = slideShapes.Sum(shapes => shapes.OfType<OdpTable>()
            .Count(HasUnmappedOdpTableVisibility));
        int unsupportedEmbeddedFonts = CountUnmappedOdpEmbeddedFonts(source);
        int unsupportedOdpTextLayout = CountUnmappedOdpTextLayout(source);
        int unsupportedOdpTextEffects = CountUnmappedOdpTextEffects(source);
        int approximatedTextDecorations = CountNonSolidTextDecorations(source);
        int unsupportedWritingModes = 0, approximatedParagraphAlignments = 0;
        int approximatedFontFamilyLists = 0, unsupportedFontFamilies = 0;
        var pendingInternalLinks = new List<(PowerPointTextRun Run, int SlideIndex)>();

        string slideNumber = string.Empty;
        var bulletPictures = new Dictionary<string, string>(StringComparer.Ordinal);
        var fields = new Dictionary<XElement, bool>();
        void CopyParagraphs(IReadOnlyList<OdpParagraph> sourceParagraphs,
            Func<IEnumerable<string>, IReadOnlyList<PowerPointParagraph>> setParagraphs, Func<string?, string?>? readField = null, OdpShape? owner = null, OdpTableCell? darkCell = null, OdpTableCell? cell = null, XElement? notesElement = null) =>
            CopyOdpParagraphsToPowerPoint(source, sourceParagraphs, setParagraphs, slides,
                pendingInternalLinks, effective, textCaseCulture, ref paragraphs, ref textRuns, ref hyperlinks,
                ref externalHyperlinks, ref unsupportedHyperlinks, ref unsupportedHyperlinkBehaviors, ref approximatedRuns,
                ref skippedBasicFormatting, ref unsupportedWritingModes,
                ref approximatedParagraphAlignments, ref unsupportedMeasurements,
                ref approximatedFontFamilyLists, ref unsupportedFontFamilies,
                readField ?? (name => name == OdpPageNumberField.ToString() ? slideNumber : null), owner, darkCell, cell, bulletPictures, masterText.DateField, fields, notesElement);

        bool AddShapeText(PowerPointSlide targetSlide, OdpShape shape, List<OdpParagraph> shapeParagraphs, Func<string?, string?>? readField = null) {
            if (!TryReadOdpTextBox(shape, out OfficeRect bounds)) {
                unsupportedMeasurements++;
                return false;
            }
            // The text of a line stands on the line, and the text of a picture on the picture, without a shape of its own.
            bool plain = shape is OdpTextBox or OdpLine or OdpImage || shape.Element.Name.LocalName is "connector" or "measure" or "frame" or "control";
            OdfDrawnShape? drawn = shape is OdpLine or OdpImage || shape.Element.Name.LocalName == "control" ? null : OdgPage.ReadDrawnShape(source, shape.Element);
            PowerPointTextBox? converted = null;
            if (!plain && drawn != null) converted = AddOdpDrawnShape(targetSlide, shape, drawn, holdsText: true, effective, ref unsupportedMeasurements) as PowerPointTextBox;
            else if (shape.Element.Name.LocalName is "connector" or "measure" && drawn != null) AddOdpDrawnShape(targetSlide, shape, drawn, holdsText: false, effective, ref unsupportedMeasurements);
            if (converted == null) {
                converted = plain ? targetSlide.AddTextBox(string.Empty, bounds)
                    : targetSlide.AddTextShape(ReadOdpPreset(shape), string.Empty, bounds.Left, bounds.Top, bounds.Width, bounds.Height);
                converted.Name = shape.Name;
                converted.Hidden = shape.Hidden;
                if (shape is OdpTextBox) PlaceOdpShape(shape, drawn, converted, ref unsupportedMeasurements, paint: effective.IncludeBasicFormatting);
                if (!plain) unsupportedMeasurements += CopyShapeAppearance(shape, converted, effective);
            }
            if (shape.Element.Name.LocalName is not ("line" or "connector" or "measure") && effective.IncludeBasicFormatting) {
                CopyTextPlacement(shape, converted);
                CopyOdpTextFrame(shape, drawn, converted);
            }
            CopyParagraphs(shapeParagraphs, paragraphTexts => converted.SetParagraphs(paragraphTexts), readField, shape);
            return true;
        }

        bool AddObjectText(PowerPointSlide targetSlide, OdpShape shape) {
            string text = ReadOdpObjectText(source, shape);
            if (text.Length == 0 || !TryReadOdpTextBox(shape, out OfficeRect bounds)) return false;
            PowerPointTextBox converted = targetSlide.AddTextBox(text, bounds);
            converted.Name = shape.Name;
            converted.Hidden = shape.Hidden;
            objectTexts++;
            return true;
        }

        void ConvertShape(PowerPointSlide targetSlide, OdpShape shape) {
            int shapesBefore = targetSlide.Shapes.Count;
            List<OdpParagraph> shapeParagraphs = shape is OdpTextBox or OdpTable ? new List<OdpParagraph>() : ReadOdpParagraphs(source, shape.Element);
            // The words of a formula or chart belong to its picture or to a text box of their own.
            if (shape.Element.Element(OdfNamespaces.Draw + "object") != null && (shape is OdpImage || ReadOdpObjectText(source, shape).Length > 0))
                shapeParagraphs.RemoveAll(static paragraph => paragraph.Element.Ancestors(OdfNamespaces.Draw + "object").Any());
            bool wroteObjectText = false, hasText = HasOdpText(shapeParagraphs);
            if (shape is not OdpTextBox &&
                shape.Element.Attribute(OdfNamespaces.Presentation + "class") != null)
                unsupportedPlaceholderRoles++;
            if (shape.Element.Element(OdfNamespaces.Draw + "plugin") != null && TryToPowerPointBox(shape, out OfficeRect mediaBounds) &&
                AddPowerPointMedia(source, shape.Element, targetSlide, mediaBounds, effective.IncludeImages, out bool lostPicture, out bool lostVolume) is { } media) {
                if (lostPicture) unsupportedPictures++;
                if (lostVolume) mediaPlayback++;
                PlaceOdpShape(shape, OdgPage.ReadDrawnShape(source, shape.Element), media, ref unsupportedMeasurements, paint: false);
                media.Name = shape.Name;
                media.Hidden = shape.Hidden;
                mediaFrames++;
                // The picture of a sound or video is part of it.
                hasText = false;
            } else if (shape is OdpTextBox textBox) {
                if (!TryToPowerPointBox(textBox, out OfficeRect textBoxBounds)) {
                    unsupportedMeasurements++;
                    unsupportedShapes++;
                    return;
                }
                IReadOnlyList<OdpParagraph> sourceParagraphs = textBox.Paragraphs;
                listParagraphs += textBox.Lists.Sum(list => list.Items.Count);
                PowerPointTextBox converted = targetSlide.AddTextBox(string.Empty,textBoxBounds);
                OdfDrawnShape? frame = OdgPage.ReadDrawnShape(source, textBox.Element);
                converted.Name = textBox.Name;
                converted.Hidden = textBox.Hidden;
                if (textBox.PresentationClass != null) {
                    PowerPointPlaceholderType? placeholderType = GetPowerPointPlaceholderType(textBox.PresentationClass);
                    if (placeholderType.HasValue) {
                        converted.PlaceholderType = placeholderType.Value;
                        mappedPlaceholderRoles++;
                    } else {
                        unsupportedPlaceholderRoles++;
                    }
                }
                PlaceOdpShape(textBox, frame, converted, ref unsupportedMeasurements, paint: effective.IncludeBasicFormatting);
                if (effective.IncludeBasicFormatting) {
                    CopyTextPlacement(textBox, converted);
                    CopyOdpTextFrame(textBox, frame, converted);
                }
                CopyParagraphs(sourceParagraphs, paragraphTexts => converted.SetParagraphs(paragraphTexts), null, textBox);
                textBoxes++;
            } else if (shape is OdpImage image) {
                if (!effective.IncludeImages) unsupportedPictures++;
                else try {
                    byte[] imageBytes = image.ToBytes();
                    if (!OfficeImageReader.TryIdentifyByContent(imageBytes, image.Path, out OfficeImageInfo imageInfo)) {
                        unsupportedPictures++;
                    } else if (!TryToPowerPointBox(image, out OfficeRect imageBounds)) {
                        unsupportedMeasurements++;
                        unsupportedPictures++;
                    } else {
                        using var stream = new MemoryStream(imageBytes, writable: false);
                        PowerPointImage converted = targetSlide.AddImage(stream, imageBounds);
                        // Import retains the source frame, including intentional stretching.
                        converted.Bounds = imageBounds;
                        converted.Name = image.Name;
                        PlaceOdpShape(image, OdgPage.ReadDrawnShape(source, image.Element), converted, ref unsupportedMeasurements, paint: false);
                        unsupportedMeasurements += CopyShapeAppearance(image, converted, effective);
                        unsupportedImageCrop += ApplyOdpCrop(image, imageInfo, converted);
                        pictures++;
                    }
                } catch (Exception exception) when (exception is OfficeLimitExceededException or NotSupportedException || exception is InvalidDataException ||
                    exception is ArgumentException) {
                    unsupportedPictures++;
                }
                // A formula or chart whose picture cannot be used still shows its words.
                if (targetSlide.Shapes.Count == shapesBefore && !AddObjectText(targetSlide, shape)) {
                    shapeParagraphs = ReadOdpParagraphs(source, shape.Element);
                    hasText = HasOdpText(shapeParagraphs);
                }
            } else if (shape is OdpTable table) {
                if (!TryToPowerPointBox(table, out OfficeRect tableBounds)) {
                    unsupportedMeasurements++;
                    unsupportedShapes++;
                    return;
                }
                IReadOnlyList<OdpTableRow> rows = table.Rows;
                int rowCount = Math.Max(1, rows.Count);
                if (rowCount > effective.MaxTableRows) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableRows", effective.MaxTableRows, message: $"ODP table rows ({rowCount}) exceed the configured conversion limit ({effective.MaxTableRows}).");
                }
                OdpTableRow[] sourceRows = rows.ToArray();
                int columnCount = Math.Max(ReadOdpDeclaredTableColumns(table, effective.MaxTableColumns),
                    Math.Max(1, sourceRows.Select(row => row.Cells.Count).DefaultIfEmpty(1).Max()));
                if (columnCount > effective.MaxTableColumns) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.OpenDocument, "MaxTableColumns", effective.MaxTableColumns, message: $"ODP table columns ({columnCount}) exceed the configured conversion limit ({effective.MaxTableColumns}).");
                }
                PowerPointTable converted = targetSlide.AddTableAt(rowCount, columnCount, tableBounds.Left, tableBounds.Top, tableBounds.Width, tableBounds.Height);
                converted.Name = table.Name;
                unsupportedMeasurements += CopyShapeAppearance(table, converted, effective);
                (List<OfficeLength?> widths, List<OfficeLength?> heights) = table.ReadSizes(columnCount, rowCount);
                IReadOnlyList<PowerPointTableColumn> targetColumns = converted.Columns;
                IReadOnlyList<PowerPointTableRow> targetRows = converted.Rows;
                double[] given = widths.Where(IsTableSize).Select(static width => width!.Value.ToPoints()).ToArray();
                if (given.Length > 0) {
                    // Columns without a width share what the others leave of the table.
                    double rest = tableBounds.Width.ToPoints() - given.Sum();
                    OfficeLength shared = OfficeLength.Points(rest > 0 && given.Length < columnCount ? rest / (columnCount - given.Length) : given.Average());
                    for (int column = 0; column < columnCount; column++)
                        targetColumns[column].Width = column < widths.Count && IsTableSize(widths[column]) ? widths[column] : shared;
                }
                for (int row = 0; row < heights.Count; row++) if (IsTableSize(heights[row])) targetRows[row].Height = heights[row];
                var merges = new List<(int Row, int Column, int RowSpan, int ColumnSpan)>();
                for (int row = 0; row < sourceRows.Length; row++) {
                    IReadOnlyList<OdpTableCell> cells = sourceRows[row].Cells;
                    int column = 0;
                    foreach (OdpTableCell cell in cells) {
                        if (!cell.IsCovered) {
                            int targetColumn = column;
                            if (effective.IncludeBasicFormatting) CopyOdpCellAppearance(cell, converted.GetCell(row, column), converted, row, column);
                            listParagraphs += cell.Element.Descendants(OdfNamespaces.Text + "list-item").Count();
                            CopyParagraphs(ReadOdpParagraphs(source, cell.Element), paragraphTexts => converted.GetCell(row, targetColumn).SetParagraphs(paragraphTexts),
                                darkCell: effective.IncludeBasicFormatting && IsDarkOdpCell(converted.GetCell(row, column)) ? cell : null, cell: cell);
                            if (cell.RowSpan > 1 || cell.ColumnSpan > 1)
                                merges.Add((row, column, cell.RowSpan, cell.ColumnSpan));
                        }
                        column++;
                    }
                }
                foreach (var merge in merges) converted.MergeCells(merge.Row, merge.Column,
                    merge.Row + merge.RowSpan - 1, merge.Column + merge.ColumnSpan - 1);
                tables++;
            } else if (shape.Element.Element(OdfNamespaces.Draw + "object") != null && AddObjectText(targetSlide, shape)) {
                wroteObjectText = true;
            } else if (hasText && shape is not (OdpImage or OdpLine)) {
                if (AddShapeText(targetSlide, shape, shapeParagraphs)) shapeTexts++;
                else unsupportedShapes++;
            } else if (OdgPage.ReadDrawnShape(source, shape.Element) is { } drawn &&
                AddOdpDrawnShape(targetSlide, shape, drawn, holdsText: false, effective, ref unsupportedMeasurements) != null) {
                basicShapes++;
            } else if (shape is OdpRectangle or OdpEllipse or OdpLine) {
                unsupportedMeasurements++;
                unsupportedShapes++;
                return;
            } else if (!AddObjectText(targetSlide, shape)) {
                unsupportedShapes++;
            }
            if (targetSlide.Shapes.Count > shapesBefore) CopyOdpDescription(source, shape, targetSlide.Shapes[targetSlide.Shapes.Count - 1]);
            if (hasText && (wroteObjectText || shape is OdpImage or OdpLine) && AddShapeText(targetSlide, shape, shapeParagraphs)) shapeTexts++;
            HideOdpGroupMembers(shape, targetSlide, shapesBefore);
            if (!effective.IncludeBasicFormatting && HasBasicFormatting(shape)) skippedBasicFormatting++;
            if (HasUnmappedOdpTransform(source, shape)) transformedShapes++;
        }

        for (int slideIndex = 0; slideIndex < slideShapes.Length; slideIndex++) {
            OdpSlide sourceSlide = slides[slideIndex];
            slideNumber = (slideIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            PowerPointSlide targetSlide = target.AddSlide();
            targetSlide.Name = sourceSlide.Name;
            targetSlide.Hidden = sourceSlide.Hidden;
            var slideBackground = ReadOdpSlideBackground(source, sourceSlide);
            if (!ApplyOdpSlideBackground(source, sourceSlide, slideBackground, targetSlide, pageWidth, pageHeight)) unsupportedSlideBackgrounds++;
            TransitionOutcome transition = MapTransition(source, sourceSlide, targetSlide, out bool unsupportedTransition);
            if (transition.Approximated) approximatedTransitions++;
            else if (transition.Mapped) transitions++;
            if (unsupportedTransition || transition.TimingLost || HasUnmappedOdpTransitionTiming(source, sourceSlide)) unsupportedTransitions++;
            if (slideShapes[slideIndex].Any(shape => shape.Element.Attribute(OdfNamespaces.Draw + "z-index") != null))
                unsupportedShapes++;

            // A shape that paints the background stays behind the shapes of the master, so it moves to the layout with them.
            int painted = targetSlide.Shapes.Count;
            var ofMaster = masterText.Read(sourceSlide, slideIndex + 1).ToList();
            var shared = ofMaster.Where(static item => item.Shared).ToList();
            if (shared.Count > 0) {
                string key = string.Join("|", shared.Select(item => string.Join(".", item.Shape.Element.AncestorsAndSelf().TakeWhile(static element => element.Name != OdfNamespaces.Style + "master-page")
                    .Select(static element => element.ElementsBeforeSelf().Count().ToString(CultureInfo.InvariantCulture))))) + "|" + sourceSlide.MasterPageName +
                    (painted > 0 && slideBackground.Loss ? "|" + (string?)sourceSlide.Element.Attribute(OdfNamespaces.Draw + "style-name") : string.Empty);
                if (!masterLayouts.TryGetValue(key, out PowerPointSlideLayout? layout)) {
                    shared.ForEach(ConvertMasterShape);
                    if (targetSlide.Shapes.Count > painted) {
                        masterShapes += targetSlide.Shapes.Count - painted;
                        layout = targetSlide.MoveShapesToNewLayout(0, sourceSlide.MasterPageName ?? "Master");
                        // The pictures moved with the shapes.
                        bulletPictures.Clear();
                    }
                    masterLayouts.Add(key, layout);
                } else if (layout != null) {
                    targetSlide.Shapes.Take(painted).ToList().ForEach(static shape => shape.Remove());
                    targetSlide.SetLayout(layout);
                }
            }
            ofMaster.Where(static item => !item.Shared).ToList().ForEach(ConvertMasterShape);

            void ConvertMasterShape((OdpShape Shape, List<OdpParagraph> Paragraphs, Func<string?, string?> Field, bool Shared) item) {
                (OdpShape shape, List<OdpParagraph> shapeParagraphs, Func<string?, string?> readField, bool sharedShape) = item;
                if (shownMasterShapes.Add(shape.Element) && HasUnmappedOdpShapeAppearance(source, shape)) unsupportedShapeAppearance++;
                int shapesBefore = targetSlide.Shapes.Count;
                if (shape is OdpImage or OdpTable || shapeParagraphs.Count == 0) {
                    ConvertShape(targetSlide, shape);
                    if (!sharedShape) masterArtwork += targetSlide.Shapes.Count - shapesBefore;
                    return;
                }
                if (!AddShapeText(targetSlide, shape, shapeParagraphs, readField)) return;
                CopyOdpDescription(source, shape, targetSlide.Shapes[targetSlide.Shapes.Count - 1]);
                if (!sharedShape) masterTexts++;
                HideOdpGroupMembers(shape, targetSlide, shapesBefore);
            }
            comments += CopyOdpComments(sourceSlide, targetSlide, ref shortenedComments);

            var animationWriter = new PowerPointAnimationWriter(source, targetSlide);
            foreach (OdpShape shape in slideShapes[slideIndex]) {
                int shapesBefore = targetSlide.Shapes.Count;
                ConvertShape(targetSlide, shape);
                if (targetSlide.Shapes.Count > shapesBefore) animationWriter.Add(shape.Element, targetSlide.Shapes[shapesBefore]);
            }
            AnimationOutcome animated = animationWriter.Write(slides[slideIndex].Element);
            animations += animated.Converted;
            approximatedAnimations += animated.Approximated;
            unsupportedAnimations += animated.Lost;

            if (sourceSlide.SpeakerNotes != null) {
                noteContainers++;
                if (HasUnmappedOdpNoteContent(source, sourceSlide)) unsupportedNoteContent++;
            }
            if (effective.IncludeSpeakerNotes && sourceSlide.SpeakerNotes != null) {
                IReadOnlyList<OdpParagraph> noteParagraphs = sourceSlide.SpeakerNotes.Paragraphs;
                if (noteParagraphs.Any(paragraph => paragraph.Text.Length > 0)) {
                    CopyParagraphs(noteParagraphs, paragraphTexts => targetSlide.Notes.SetParagraphs(paragraphTexts), notesElement: sourceSlide.Element.Element(OdfNamespaces.Presentation + "notes"));
                    notes++;
                }
            } else if (!effective.IncludeSpeakerNotes && sourceSlide.SpeakerNotes != null &&
                       sourceSlide.SpeakerNotes.Paragraphs.Any(paragraph => paragraph.Text.Length > 0)) {
                skippedNotes++;
            }
        }

        foreach ((PowerPointTextRun run, int slideIndex) in pendingInternalLinks) {
            run.Hyperlink(target.Slides[slideIndex]);
        }

        foreach (PowerPointSlideLayout? layout in masterLayouts.Values) if (layout != null) PowerPointSlide.RemoveUnusedPlaceholders(layout);

        AddConverted(report, "slides", source.Slides.Count);
        AddConverted(report, "text-boxes", textBoxes);
        AddConverted(report, "paragraphs", paragraphs);
        AddConverted(report, "text-runs", textRuns);
        AddConverted(report, "images", pictures);
        AddConverted(report, "tables", tables);
        AddConverted(report, "paragraph-fields", fields.Values.Count(static kept => kept));
        AddUnsupported(report, "media-playback", mediaPlayback, "The volume of sounds and videos was not transferred to PowerPoint.");
        AddConverted(report, "media", mediaFrames);
        AddConverted(report, "animations", animations);
        AddApproximated(report, "animation-timing", approximatedAnimations, "Animations that end early or start after another one, change color in steps, pass through more than two colors or use an effect that PowerPoint cannot play in reverse were simplified.");
        AddUnsupported(report, "animations", unsupportedAnimations, "Sounds of animations, and animations that PowerPoint has no name for, were not transferred.");
        AddConverted(report, "basic-shapes", basicShapes);
        AddConverted(report, "speaker-notes", notes);
        AddConverted(report, "placeholder-roles", mappedPlaceholderRoles);
        AddUnsupported(report, "placeholder-roles", unsupportedPlaceholderRoles,
            "This ODP presentation class has no matching PowerPoint shape placeholder role.");
        AddConverted(report, "slide-transitions", transitions);
        AddApproximated(report, "slide-transitions", approximatedTransitions, "ODP transitions without a PowerPoint counterpart became a similar one.");
        if (listParagraphs > 0) report.Add("text-lists", OdfConversionMappingStatus.Approximated, listParagraphs,
            "ODP bullets and numbers became the closest PowerPoint bullet or numbering scheme.");
        if (approximatedRuns > 0) report.Add("inline-formatting", OdfConversionMappingStatus.Approximated, approximatedRuns,
            "Inline ODP elements outside plain text, spans, and hyperlinks were flattened to text.");
        if (approximatedTextDecorations > 0) report.Add("text-decorations", OdfConversionMappingStatus.Approximated,
            approximatedTextDecorations, "Patterned ODF line-through and non-wave patterned double underline variants are simplified to PowerPoint's nearest native decoration.");
        if (approximatedFontFamilyLists > 0) report.Add("font-family-fallbacks", OdfConversionMappingStatus.Approximated,
            approximatedFontFamilyLists, "PowerPoint run properties retain the first ODF font family but cannot retain the authored fallback list.");
        AddUnsupported(report, "font-families", unsupportedFontFamilies,
            "Malformed ODF font-family syntax was omitted instead of being emitted as an invalid PowerPoint typeface name.");
        AddUnsupported(report, "writing-mode", unsupportedWritingModes,
            "Vertical and unsupported ODF writing modes cannot be represented by the PowerPoint paragraph model.");
        if (approximatedParagraphAlignments > 0) report.Add("paragraph-alignments",
            OdfConversionMappingStatus.Approximated, approximatedParagraphAlignments,
            "Logical ODF start/end alignment is projected to the matching physical PowerPoint edge.");
        AddUnsupported(report, "hyperlinks", unsupportedHyperlinks,
            "Hyperlink targets that could not be resolved as slides or valid URI references were omitted.");
        AddUnsupported(report, "hyperlink-target-behavior", unsupportedHyperlinkBehaviors,
            "ODF target-frame-name and XLink show behavior have no equivalent in PowerPoint run hyperlinks and were omitted.");
        if (skippedBasicFormatting > 0) report.Add("basic-formatting", OdfConversionMappingStatus.Skipped, skippedBasicFormatting,
            "Common text, fill, and outline formatting was omitted because IncludeBasicFormatting is disabled.");
        if (skippedNotes > 0) report.Add("speaker-notes", OdfConversionMappingStatus.Skipped, skippedNotes,
            "Speaker notes were omitted because IncludeSpeakerNotes is disabled.");
        AddUnsupported(report, "slide-transitions", unsupportedTransitions, "An unknown ODP transition, its sound or timing that cannot be read was omitted.");
        AddUnsupported(report, "speaker-notes", unsupportedNoteContent,
            "ODP speaker-note drawings, frame geometry and style, images, and tables outside plain text paragraphs were omitted.");
        AddUnsupported(report, "images", unsupportedPictures, "Images disabled by options or using an unsupported PowerPoint image format were skipped.");
        AddUnsupported(report, "shapes", unsupportedShapes, "Explicit ODF z-order and unsupported drawing elements without text are not translated.");
        AddUnsupported(report, "slide-backgrounds", unsupportedSlideBackgrounds,
            "ODP slide background with a hatch, transparency, hidden master background or unreadable definition was omitted or simplified.");
        AddUnsupported(report, "shape-appearance", unsupportedShapeAppearance,
            "ODP graphic styling outside fills, gradients, lines, dashes, arrowheads and opacity was omitted.");
        AddUnsupported(report, "shape-appearance", unsupportedImageCrop,
            "ODP image crop with malformed, negative, collapsed, or unrepresentable source offsets, vector content, or unavailable intrinsic dimensions was omitted; image bytes and frame bounds were retained.");
        AddUnsupported(report, "text-box-chains", CountUnmappedOdpTextBoxChains(source),
            "Linked ODP text boxes were converted as independent boxes; text flow between frames was not retained.");
        AddUnsupported(report, "text-box-layout", CountUnmappedOdpTextBoxLayout(source),
            "Authored ODP text-box sizing and layout attributes were not transferred to PowerPoint.");
        AddApproximated(report, "slide-headers-footers", masterText.Shown,
            "ODP slide footers and dates became ordinary text boxes on each slide.");
        AddConverted(report, "slide-headers-footers", masterText.CurrentDates);
        AddApproximated(report, "slide-headers-footers", masterText.OtherDates,
            "ODP dates that show the current day became the PowerPoint date that is most like them. They take its form once PowerPoint updates them.");
        AddUnsupported(report, "slide-headers-footers", masterText.Omitted,
            "ODP headers, unused declarations, and footers or dates the slide has no place for or that show the current time were not transferred to PowerPoint.");
        AddConverted(report, "master-shapes", masterShapes);
        AddApproximated(report, "master-text", masterTexts, "Text of ODP master pages was copied to each slide that shows it.");
        AddApproximated(report, "master-artwork", masterArtwork, "Pictures and shapes of ODP master pages were copied to each slide that shows them.");
        AddApproximated(report, "shape-text", shapeTexts,
            "Text inside ODP shapes, connectors, lines and pictures is kept in PowerPoint shapes and text boxes; forms without a PowerPoint counterpart became rectangles.");
        AddApproximated(report, "object-text", objectTexts,
            "Formulas, charts and form fields without a picture became text boxes with their words.");
        AddApproximated(report, "shape-groups", containers.Count(static container => container.Name == OdfNamespaces.Draw + "g"),
            "The shapes of ODP groups were transferred one by one, without the group.");
        AddUnsupported(report, "shape-hyperlinks", containers.Count(static container => container.Name == OdfNamespaces.Draw + "a"),
            "Links on whole ODP shapes were not transferred to PowerPoint.");
        AddConverted(report, "annotations", comments - shortenedComments);
        AddApproximated(report, "annotations", shortenedComments, "ODP comments over 32,000 characters and author names over 52 characters were shortened to what PowerPoint accepts.");
        AddUnsupported(report, "shape-accessibility", unsupportedShapeAccessibility,
            "The title and description of ODP shape groups and links were not transferred to PowerPoint.");
        AddUnsupported(report, "table-appearance", unsupportedTableAppearance,
            "ODP table, row, column, or cell styles and grouped table rows were not translated.");
        AddUnsupported(report, "table-visibility", unsupportedTableVisibility,
            "Collapsed or filtered ODP table rows and columns became visible in PowerPoint.");
        AddUnsupported(report, "table-protection", CountUnmappedOdpTableProtection(source),
            "Protected ODP tables or cells became editable in PowerPoint.");
        AddUnsupported(report, "shape-layers", CountUnmappedOdpShapeLayers(source),
            "ODP drawing-layer visibility, print, or editing behavior was not transferred to PowerPoint.");
        AddUnsupported(report, "navigation-order", CountUnmappedOdpNavigationOrder(source),
            "ODP authored keyboard navigation order was not transferred to PowerPoint.");
        AddUnsupported(report, "embedded-fonts", unsupportedEmbeddedFonts,
            "Embedded ODF font faces were not transferred to PowerPoint.");
        AddUnsupported(report, "paragraph-layout", unsupportedOdpTextLayout,
            "ODP character spacing, tab leaders, default alignment, borders and other paragraph settings without a PowerPoint counterpart were not transferred.");
        AddUnsupported(report, "text-effects", unsupportedOdpTextEffects,
            "ODP text effects and properties outside the mapped formatting subset were not transferred to PowerPoint.");
        AddUnsupported(report, "text-headings", CountUnmappedOdpHeadings(source),
            "ODP heading outline levels were flattened to ordinary PowerPoint paragraphs.");
        AddUnsupported(report, "table-values", slideShapes.Sum(shapes => shapes.OfType<OdpTable>()
                .Count(HasUnmappedOdpTableValues)),
            "Typed ODP table-cell values were not transferred to PowerPoint.");
        AddUnsupported(report, "shape-transforms", transformedShapes, "Raw ODF transform expressions are not translated.");
        AddUnsupported(report, "relative-measurements", unsupportedMeasurements,
            "Relative or unsupported ODF text measurements could not be projected to fixed PowerPoint point sizes and were omitted.");
        int approximatedOdpMasterLayouts = CountUnmappedOdpMasterLayouts(source, shownMasterShapes);
        if (approximatedOdpMasterLayouts > 0) report.Add("masters-layouts", OdfConversionMappingStatus.Approximated,
            approximatedOdpMasterLayouts,
            "Effective solid backgrounds and common placeholder roles are retained, but distinct ODP masters, layouts, drawing content, and placeholder geometry are not reconstructed.");
        AddUnsupported(report, "handout-master", CountUnmappedOdpHandoutMasters(source),
            "ODP handout master layout and drawing content were not transferred to PowerPoint.");
        AddUnmappedOdfFindings(source.InspectFeatures(), report, externalHyperlinks, noteContainers,
            source.MasterPages.Count, transitions + approximatedTransitions + unsupportedTransitions, comments, mediaFrames,
            // Fields of master pages that no slide shows belong to the placeholders of its layout.
            fields.Keys.Concat(source.MasterPages.SelectMany(static page => page.Element.Descendants())
                .Where(static item => !item.Ancestors(OdfNamespaces.Presentation + "notes").Any())).Distinct().Count(static item => OdtField.TryGetKind(item.Name, out _)));
        AddUnsupported(report, "custom-shows", CountUnmappedOdpCustomShows(source),
            "ODP named custom slide shows were not transferred to PowerPoint.");
        AddUnsupported(report, "slide-show-settings", CountUnmappedOdpSlideShowSettings(source),
            "ODP slide-show playback settings were not transferred to PowerPoint.");
        return new OdfConversionResult<PowerPointDocument>(target, report).ApplyPolicy(effective.LossPolicy);
    }

    private static bool TryResolveSlideFragment(
        string href,
        IReadOnlyList<OdpSlide> slides,
        out int zeroBasedIndex) {
        zeroBasedIndex = -1;
        if (!OdfUriReference.TryDecodeFragment(href, out string fragment)) return false;
        for (int index = 0; index < slides.Count; index++) {
            if (!string.Equals(slides[index].Name, fragment, StringComparison.Ordinal)) continue;
            zeroBasedIndex = index;
            return true;
        }
        const string prefix = "slide-";
        if (fragment.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
            && int.TryParse(fragment.Substring(prefix.Length), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out int oneBased)
            && oneBased >= 1 && oneBased <= slides.Count) {
            zeroBasedIndex = oneBased - 1;
            return true;
        }
        return false;
    }

    private static bool IsExternalOdfHref(string href) =>
        !string.IsNullOrWhiteSpace(href) && !href.StartsWith("#", StringComparison.Ordinal)
        && (href.StartsWith("//", StringComparison.Ordinal) || Uri.TryCreate(href, UriKind.Absolute, out _));

    private static void AddUnmappedOdfFindings(
        OdfFeatureReport features,
        OdfConversionReport report,
        int hyperlinks,
        int notes,
        int masterPages,
        int transitions,
        int comments,
        int media,
        int fields) {
        foreach (OdfFeatureDiagnostic diagnostic in features.Diagnostics) {
            report.Add("source-inspection", OdfConversionMappingStatus.Unsupported, 1,
                diagnostic.Code + " in " + diagnostic.PartPath + ": " + diagnostic.Message);
        }
        int remainingHyperlinks = hyperlinks, remainingNotes = notes;
        int remainingMasterPages = masterPages, remainingTransitions = transitions;
        foreach (OdfFeatureFinding finding in features.Findings) {
            int handled = 0;
            if (finding.Name == "external-links") handled = Consume(ref remainingHyperlinks, finding.Count);
            else if (finding.Name == "presentation-notes") handled = Consume(ref remainingNotes, finding.Count);
            else if (finding.Name == "master-pages") handled = Consume(ref remainingMasterPages, finding.Count);
            else if (finding.Name == "presentation-transitions") handled = Consume(ref remainingTransitions, finding.Count);
            else if (finding.Name == "annotations") handled = Consume(ref comments, finding.Count);
            else if (finding.Name == "text-fields") handled = Consume(ref fields, finding.Count);
            else if (finding.Name == "embedded-media") handled = Consume(ref media, finding.Count);
            // The animations say themselves what was not transferred. Files before ODF 1.2 have animations of another kind.
            else if (finding.Name == "presentation-animations" && finding.Support == OdfFeatureSupport.Editable) handled = finding.Count;
            int remaining = Math.Max(0, finding.Count - handled);
            if (remaining > 0) report.Add("source-" + finding.Name, OdfConversionMappingStatus.Unsupported, remaining,
                "The source ODP feature cannot be transferred to PPTX by this adapter.");
        }
    }

    private static int Consume(ref int available, int requested) {
        int consumed = Math.Min(available, requested);
        available -= consumed;
        return consumed;
    }

    private static bool IsLight(OfficeColor color) => color.R + color.G + color.B > 600;

    private static void ApplyPowerPointRun(PowerPointTextRun source, OdpRun target,
        PowerPointOdpSettings options, OfficeColor? inheritedColor, bool bold, PowerPointEffectiveRunStyle? inherited) {
        if (options.IncludeBasicFormatting) ApplyPowerPointRun(source, target.EnsureStyle(), inheritedColor, bold, inherited);
    }

    private static void ApplyPowerPointRun(PowerPointTextRun source, OdpHyperlink target,
        PowerPointOdpSettings options, OfficeColor? inheritedColor, bool bold, PowerPointEffectiveRunStyle? inherited) {
        if (options.IncludeBasicFormatting) ApplyPowerPointRun(source, target.EnsureStyle(), inheritedColor, bold, inherited);
    }

    private static void ApplyPowerPointRun(PowerPointTextRun source, OdfStyle target, OfficeColor? inheritedColor, bool bold, PowerPointEffectiveRunStyle? inherited) {
        ApplyPowerPointRun(source, target);
        if (bold) target.Bold = true;
        if (inherited is { } shown) {
            // What the text takes from its box, the layout and the master. ODP has no layouts that could supply it.
            if (shown.Bold == true) target.Bold = true;
            if (shown.Italic == true) target.Italic = true;
            target.FontSize = OfficeLength.Points(shown.FontSizePoints ?? PowerPointTextDefaults.DefaultFontSizePoints);
            if (shown.FontName != null) target.FontFamily = shown.FontName;
            if (shown.Capitalization == OfficeCapitalization.AllCaps) target.TextCase = OfficeTextCase.Uppercase;
            if (shown.Capitalization == OfficeCapitalization.SmallCaps) target.SmallCaps = true;
        }
        // Black is what text without a color shows anyway.
        if (inheritedColor is not { } color || color.R + color.G + color.B == 0) return;
        target.Color = ParseColor(color.ToRgbHex());
        if (source.HidesUnderline) SetUnderlineColor(target, color);
    }

    private static void ApplyPowerPointRun(PowerPointTextRun source, OdfStyle target) {
        target.Bold = source.Bold ? true : (bool?)null;
        target.Italic = source.Italic ? true : (bool?)null;
        ApplyPowerPointTextSemantics(source, target);
        if (source.FontSize.HasValue) target.FontSize = source.FontSize.Value;
        target.FontFamily = source.FontFamily;
        if (source.Color is { IsThemeRole: false } color) target.Color = ParseColor(color.ToRgbHex());
        if (source.BackgroundColor is { IsThemeRole: false } background) target.TextBackgroundColor = ParseColor(background.ToRgbHex());
    }

    private static bool HasBasicFormatting(PowerPointTextRun run) =>
        run.Bold || run.Italic || run.Underline || run.Strikethrough || run.FontSize.HasValue ||
        run.UnderlineStyle.HasValue || run.StrikethroughStyle.HasValue || run.BaselinePercent.HasValue || run.Capitalization.HasValue ||
        !string.IsNullOrWhiteSpace(run.FontFamily) || run.Color.HasValue ||
        run.BackgroundColor.HasValue;

    private static bool HasBasicFormatting(OdpRun run) =>
        run.Bold.HasValue || run.Italic.HasValue || run.Underline.HasValue || run.Strikethrough.HasValue ||
        run.NativeUnderlineStyle.HasValue || run.NativeUnderlineType.HasValue || run.NativeLineThroughStyle.HasValue ||
        run.NativeLineThroughType.HasValue || run.Baseline.HasValue || run.TextCase.HasValue || run.SmallCaps.HasValue ||
        run.FontSizeValue.HasValue || !string.IsNullOrWhiteSpace(run.FontFamily) || run.Color.HasValue || run.BackgroundColor.HasValue;

    private static bool HasBasicFormatting(OdpParagraph paragraph) =>
        paragraph.Bold.HasValue || paragraph.Italic.HasValue || paragraph.Underline.HasValue || paragraph.Strikethrough.HasValue ||
        paragraph.NativeUnderlineStyle.HasValue || paragraph.NativeUnderlineType.HasValue || paragraph.NativeLineThroughStyle.HasValue ||
        paragraph.NativeLineThroughType.HasValue || paragraph.Baseline.HasValue || paragraph.TextCase.HasValue || paragraph.SmallCaps.HasValue ||
        paragraph.FontSizeValue.HasValue || !string.IsNullOrWhiteSpace(paragraph.FontFamily) || paragraph.Color.HasValue || paragraph.BackgroundColor.HasValue;

    private static bool HasBasicFormatting(OdpHyperlink run) =>
        run.Bold.HasValue || run.Italic.HasValue || run.Underline.HasValue || run.Strikethrough.HasValue ||
        run.NativeUnderlineStyle.HasValue || run.NativeUnderlineType.HasValue || run.NativeLineThroughStyle.HasValue ||
        run.NativeLineThroughType.HasValue || run.Baseline.HasValue || run.TextCase.HasValue || run.SmallCaps.HasValue ||
        run.FontSizeValue.HasValue || !string.IsNullOrWhiteSpace(run.FontFamily) || run.Color.HasValue || run.BackgroundColor.HasValue;

    private static void SetUnderlineColor(OdfStyle target, OfficeColor color) =>
        target.SetProperty(OdfNamespaces.Style + "text-properties", OdfNamespaces.Style + "text-underline-color", OdfColor.Format(color));

    private static void ApplyPowerPointTextSemantics(PowerPointTextRun source, OdfStyle target) {
        (target.NativeUnderlineStyle, target.NativeUnderlineType) = MapPowerPointUnderline(source.ShownUnderlineStyle);
        // PowerPoint underlines a link in ODP even where the file says none, and this keeps that line from being black.
        if ((PowerPointEffectiveRunStyleResolver.ResolveUnderlineColor(source) ?? (source.HidesUnderline && source.Color is { IsThemeRole: false } text ? text : null)) is { } underline)
            SetUnderlineColor(target, underline);
        target.NativeLineThroughStyle = source.Strikethrough ? OdfTextDecorationStyle.Solid : OdfTextDecorationStyle.None;
        target.NativeLineThroughType = source.StrikethroughStyle == OfficeTextDecorationStyle.Double
            ? OdfTextDecorationType.Double
            : source.Strikethrough ? OdfTextDecorationType.Single : OdfTextDecorationType.None;
        target.Baseline = MapPowerPointTextPosition(source.BaselinePercent);
        target.TextCase = source.Capitalization == OfficeCapitalization.AllCaps
            ? OfficeTextCase.Uppercase
            : OfficeTextCase.None;
        target.SmallCaps = source.Capitalization == OfficeCapitalization.SmallCaps ? true : (bool?)null;
    }

    private static (OdfTextDecorationStyle? Style, OdfTextDecorationType? Type) MapPowerPointUnderline(
        OfficeTextDecorationStyle? style) => style switch {
        null or OfficeTextDecorationStyle.None => (OdfTextDecorationStyle.None, OdfTextDecorationType.None),
        OfficeTextDecorationStyle.Double => (OdfTextDecorationStyle.Solid, OdfTextDecorationType.Double),
        OfficeTextDecorationStyle.WavyDouble => (OdfTextDecorationStyle.Wave, OdfTextDecorationType.Double),
        OfficeTextDecorationStyle.Dotted or OfficeTextDecorationStyle.DottedHeavy => (OdfTextDecorationStyle.Dotted, OdfTextDecorationType.Single),
        OfficeTextDecorationStyle.Dashed or OfficeTextDecorationStyle.DashedHeavy => (OdfTextDecorationStyle.Dash, OdfTextDecorationType.Single),
        OfficeTextDecorationStyle.DashedLong or OfficeTextDecorationStyle.DashedLongHeavy => (OdfTextDecorationStyle.LongDash, OdfTextDecorationType.Single),
        OfficeTextDecorationStyle.DotDash or OfficeTextDecorationStyle.DotDashHeavy => (OdfTextDecorationStyle.DotDash, OdfTextDecorationType.Single),
        OfficeTextDecorationStyle.DotDotDash or OfficeTextDecorationStyle.DotDotDashHeavy => (OdfTextDecorationStyle.DotDotDash, OdfTextDecorationType.Single),
        OfficeTextDecorationStyle.Wavy or OfficeTextDecorationStyle.WavyHeavy => (OdfTextDecorationStyle.Wave, OdfTextDecorationType.Single),
        _ => (OdfTextDecorationStyle.Solid, OdfTextDecorationType.Single)
    };

    private static OfficeTextBaseline? MapPowerPointTextPosition(double? value) => value switch {
        > 0D => OfficeTextBaseline.Superscript,
        < 0D => OfficeTextBaseline.Subscript,
        0D => OfficeTextBaseline.Normal,
        _ => null
    };

    private static bool HasBasicFormatting(PowerPointShape shape) =>
        shape.ResolveFillColorForExport().HasValue || shape.ResolveOutlineColorForExport().HasValue || shape.StrokeWidth.HasValue;

    private static bool HasBasicFormatting(OdpShape shape) =>
        shape.FillColor.HasValue || shape.StrokeColor.HasValue || shape.StrokeWidthValue.HasValue;

    /// <summary>Copies fill, outline and text placement. False when a fill that ODP has could not be written.</summary>
    private static bool CopyShapeAppearance(PowerPointShape source, OdpShape target, PowerPointOdpSettings options) {
        target.Hidden = source.Hidden;
        if (!options.IncludeBasicFormatting) return true;
        // Viewers fill and outline a shape that names neither, so a shape without them says so.
        bool exact = true, drawn = target is not (OdpImage or OdpTable), filled = drawn && target is not OdpLine && TryCopyPowerPointFill(source, target, out exact);
        double fillOpacity = source.FillOpacity ?? 1D, strokeOpacity = source.StrokeOpacity ?? 1D;
        if (filled) { } else if (fillOpacity > 0D && (source.ResolveFillColorForExport() ?? source.ResolveGradientFillColorForExport()) is { } fill) {
            target.FillColor = ParseColor(fill.ToRgbHex());
            if (fillOpacity < 1D) target.FillOpacity = fillOpacity;
        } else if (drawn && target is not OdpLine) target.FillColor = null;
        if (strokeOpacity > 0D && (source.ResolveOutlineColorForExport() ?? source.ResolveGradientOutlineColorForExport()) is { } outline) {
            target.StrokeColor = ParseColor(outline.ToRgbHex());
            if (strokeOpacity < 1D) target.StrokeOpacity = strokeOpacity;
        } else if (drawn) target.StrokeColor = null;
        if (target is not OdpTable && target.StrokeColor != null) CopyPowerPointStroke(source, target);
        else if (source.StrokeWidth.HasValue) target.StrokeWidth = source.StrokeWidth.Value;
        if (source is PowerPointTextBox textBox) CopyTextPlacement(textBox, target);
        if (filled) return exact;
        return !drawn || target is OdpLine || source.FillForExport(out _, out _, out _) is var fillNode && !IsMappedPowerPointGradient(fillNode) && !IsMappedPowerPointPictureFill(fillNode);
    }

    private static int CopyShapeAppearance(OdpShape source, PowerPointShape target, PowerPointOdpSettings options) {
        target.Hidden = source.Hidden;
        if (!options.IncludeBasicFormatting) return 0;
        if (target is PowerPointTextBox textBox) CopyTextPlacement(source, textBox);
        // An empty placeholder shows its frame and prompt only while editing.
        if ((string?)source.Element.Attribute(OdfNamespaces.Presentation + "placeholder") == "true") return 0;
        // A picture covers its fill, and only a declared line frames it.
        if (target is PowerPointImage) {
            if (source.ReadGraphicProperty(OdfNamespaces.Draw + "stroke") is not ("solid" or "dash")) return 0;
            if (OdgPage.ReadDrawnShape(source.Document, source.Element)?.Parts.FirstOrDefault(static part => part.StrokeColor.HasValue) is { StrokeColor: { } line } framed) {
                ApplyOdpStroke(framed, line, target);
                return 0;
            }
        } else if (source.FillColor.HasValue) target.FillColor = source.FillColor.Value;
        if (source.StrokeColor.HasValue) target.StrokeColor = source.StrokeColor.Value;
        if (source.StrokeWidthValue.HasValue) {
            // DrawingML allows outlines from 0 through 1584 points.
            if (source.StrokeWidthValue.Value.TryToPoints(out double points) && points is >= 0D and <= 1584D) target.StrokeWidth = global::OfficeIMO.OfficeLength.Points(points);
            else return 1;
        }
        return 0;
    }

    private static void MapBackground(PowerPointSlide source, OdpSlide target, ref int converted, ref int unsupported) {
        PowerPointSlideBackground background = source.GetBackground();
        if (background.Kind == PowerPointSlideBackgroundKind.SolidColor && background.Color is { } color) {
            if (color.A != 255) unsupported++;
            else {
                target.BackgroundColor = ParseColor(color.ToRgbHex());
                converted++;
            }
        } else if (background.Kind != PowerPointSlideBackgroundKind.None) unsupported++;
    }

    private static bool TryToPowerPointBox(OdpShape shape, out OfficeRect box) {
        if (!TryGetRectPoints(shape, out double x, out double y, out double width, out double height)) {
            box = default;
            return false;
        }
        box = new OfficeIMO.OfficeRect(OfficeIMO.OfficeLength.Points(x),OfficeIMO.OfficeLength.Points(y),OfficeIMO.OfficeLength.Points(width),OfficeIMO.OfficeLength.Points(height));
        return true;
    }

    private static bool TryGetRectPoints(OdpShape shape, out double x, out double y, out double width, out double height) {
        x = y = width = height = 0D;
        if (!shape.TryReadBounds(out OfficeRect bounds)) return false;
        x = bounds.Left.ToPoints();
        y = bounds.Top.ToPoints();
        width = bounds.Width.ToPoints();
        height = bounds.Height.ToPoints();
        width = Math.Max(0.01D, width);
        height = Math.Max(0.01D, height);
        return true;
    }

    private static OfficeColor? ParseColor(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        string hex = value!.Trim().TrimStart('#');
        if (hex.Length == 8) hex = hex.Substring(0, 6);
        return hex.Length == 6 ? OfficeColor.Parse(hex) : null;
    }

    private static string FileNameForContentType(string? contentType) {
        switch ((contentType ?? string.Empty).ToLowerInvariant()) {
            case "image/jpeg": return "image.jpg";
            case "image/gif": return "image.gif";
            case "image/bmp": return "image.bmp";
            case "image/tiff": return "image.tiff";
            case "image/svg+xml": return "image.svg";
            case "image/x-emf": return "image.emf";
            case "image/x-wmf": return "image.wmf";
            default: return "image.png";
        }
    }

    private static void AddAdvancedPowerPointFindings(PowerPointFeatureReport source, OdfConversionReport target) {
        foreach (PowerPointFeatureFinding finding in source.PreservedFeatures.Concat(source.UnsupportedFeatures).Where(item => item.Count > 0)) {
            // The animations of slides say themselves what was not transferred.
            if (finding.Name == "Animations and timing" && !finding.Details.Any(static detail => detail.Contains(" layout:") || detail.Contains(" master:"))) continue;
            target.Add("source-" + Slug(finding.Name), OdfConversionMappingStatus.Unsupported, finding.Count, finding.Note);
        }
        // Editability in the PowerPoint package is not evidence that this
        // converter has an ODP representation for the same feature.
        var droppedEditableFeatures = new HashSet<string>(StringComparer.Ordinal) {
            "Custom shows",
            "VBA macros", "Transition and action sounds",
            "Embedded OLE objects"
        };
        foreach (PowerPointFeatureFinding finding in source.EditableFeatures.Where(item =>
            item.Count > 0 && droppedEditableFeatures.Contains(item.Name))) {
            target.Add("source-" + Slug(finding.Name), OdfConversionMappingStatus.Unsupported,
                finding.Count, "This editable PowerPoint feature is not transferred to ODP.");
        }
    }

    private static string Slug(string value) => new string(value.ToLowerInvariant().Select(character =>
        char.IsLetterOrDigit(character) ? character : '-').ToArray()).Trim('-');

    private static void AddConverted(OdfConversionReport report, string feature, int count) {
        if (count > 0) report.Add(feature, OdfConversionMappingStatus.Converted, count);
    }

    private static void AddApproximated(OdfConversionReport report, string feature, int count, string message) {
        if (count > 0) report.Add(feature, OdfConversionMappingStatus.Approximated, count, message);
    }

    private static void AddUnsupported(OdfConversionReport report, string feature, int count, string? message) {
        if (count > 0) report.Add(feature, OdfConversionMappingStatus.Unsupported, count, message);
    }
}
