namespace OfficeIMO.OneNote;

internal static partial class OneNoteSemanticMapper {
    private const uint JcidSectionNode = 0x00060007;
    private const uint JcidPageSeriesNode = 0x00060008;
    private const uint JcidPageNode = 0x0006000B;
    private const uint JcidOutlineNode = 0x0006000C;
    private const uint JcidOutlineElementNode = 0x0006000D;
    private const uint JcidRichTextNode = 0x0006000E;
    private const uint JcidImageNode = 0x00060011;
    private const uint JcidNumberListNode = 0x00060012;
    private const uint JcidOutlineGroup = 0x00060019;
    private const uint JcidTableNode = 0x00060022;
    private const uint JcidTableRowNode = 0x00060023;
    private const uint JcidTableCellNode = 0x00060024;
    private const uint JcidTitleNode = 0x0006002C;
    private const uint JcidPageMetadata = 0x00020030;
    private const uint JcidSectionMetadata = 0x00020031;
    private const uint JcidEmbeddedFileNode = 0x00060035;
    private const uint JcidPageManifestNode = 0x00060037;
    private const uint JcidConflictPageMetadata = 0x00020038;
    private const uint JcidRevisionMetadata = 0x00020044;
    private const uint JcidAuthor = 0x00120001;

    private const uint ContentChildNodes = 0x24001C1F;
    private const uint ElementChildNodes = 0x24001C20;
    private const uint ListNodes = 0x24001C26;
    private const uint RichEditTextUnicode = 0x1C001C22;
    private const uint ChildGraphSpaceElementNodes = 0x2C001D63;
    private const uint CachedTitleString = 0x1C001CF3;
    private const uint CachedTitleStringFromPage = 0x1C001D3C;
    private const uint StructureElementChildNodes = 0x24001D5F;
    private const uint Author = 0x1C001D75;
    private const uint AuthorOriginal = 0x20001D78;
    private const uint AuthorMostRecent = 0x20001D79;
    private const uint SectionDisplayName = 0x1C00349B;
    private const uint NotebookColor = 0x14001CBE;
    private const uint PageLevel = 0x14001DFF;
    private const uint TopologyCreationTimestamp = 0x18001C65;
    private const uint LastModifiedTimestamp = 0x18001D77;
    private const uint LastModifiedTime = 0x14001D7A;
    private const uint IsConflictPage = 0x08001D7C;
    private const uint IsDeletedGraphSpaceContent = 0x1C001DE9;
    private const uint PictureContainer = 0x20001C3F;
    private const uint EmbeddedFileContainer = 0x20001D9B;
    private const uint EmbeddedFileName = 0x1C001D9C;
    private const uint SourceFilePath = 0x1C001D9D;
    private const uint ImageFilename = 0x1C001DD7;
    private const uint ImageAltText = 0x1C001E58;
    private const uint IRecordMedia = 0x14001D24;
    private const uint AudioRecordingGuid = 0x1C001C97;
    private const uint AudioRecordingDuration = 0x14001CFD;
    private const uint PictureWidth = 0x140034CD;
    private const uint PictureHeight = 0x140034CE;
    private const uint PageWidth = 0x14001C01;
    private const uint PageHeight = 0x14001C02;
    private const uint LayoutMaxWidth = 0x14001C1B;
    private const uint LayoutMaxHeight = 0x14001C1C;
    private const uint OffsetFromParentHorizontal = 0x14001C14;
    private const uint OffsetFromParentVertical = 0x14001C15;
    private const uint LayoutTightLayout = 0x08001C00;
    private const uint OutlineElementRtl = 0x08001C34;
    private const uint TableBordersVisible = 0x08001D5E;
    private const uint TableColumnWidths = 0x1C001D66;
    private const uint CellShadingColor = 0x14001E26;
    private const uint TextRunIndex = 0x1C001E12;
    private const uint TextRunFormatting = 0x24001E13;
    private const uint Hyperlink = 0x08001E14;
    private const uint HyperlinkProtected = 0x08001E19;
    private const uint HyperlinkUrl = 0x1C001E20;
    private const uint ParagraphStyle = 0x2000342C;
    private const uint ParagraphStyleId = 0x1C00345A;
    private const uint Bold = 0x08001C04;
    private const uint Italic = 0x08001C05;
    private const uint Underline = 0x08001C06;
    private const uint Strikethrough = 0x08001C07;
    private const uint Superscript = 0x08001C08;
    private const uint Subscript = 0x08001C09;
    private const uint Font = 0x1C001C0A;
    private const uint FontSize = 0x10001C0B;
    private const uint FontColor = 0x14001C0C;
    private const uint Highlight = 0x14001C0D;
    private const uint ParagraphAlignment = 0x0C003477;
    private const uint ParagraphSpaceBefore = 0x1400342E;
    private const uint ParagraphSpaceAfter = 0x1400342F;
    private const uint ParagraphLineSpacingExact = 0x14003430;
    private const uint TextExtendedAscii = 0x1C003498;
    private const uint MathFormatting = 0x08003401;

    public static OneNoteSection MapSection(OneNoteRevisionStore store, OneNoteLoadOptions options) =>
        MapSection(store, options, OneNoteExternalFiles.CreateResolver(options, null));

    public static OneNoteSection MapSection(OneNoteRevisionStore store, OneNoteLoadOptions options, Func<string, OneNoteBinaryPayload?>? externalFiles) {
        // Property sets decoded while mapping are dropped after each page, so a large section doesn't keep every
        // decoded value alive while the rest is read. They are decoded again if saving needs them.
        OneNotePropertySetDecodeScope? propertySetScope = store.PropertySetScope;
        propertySetScope?.BeginTracking();
        try {
            return MapSection(store, options, propertySetScope, externalFiles);
        } finally {
            propertySetScope?.EndTracking();
        }
    }

    private static OneNoteSection MapSection(
        OneNoteRevisionStore store,
        OneNoteLoadOptions options,
        OneNotePropertySetDecodeScope? propertySetScope,
        Func<string, OneNoteBinaryPayload?>? externalFiles) {
        var materializer = new OneNoteObjectSpaceMaterializer(store, externalFiles, options);
        var pageMapping = new PageMappingState(options);
        OneNoteMaterializedObjectSpace sectionSpace = materializer.FindCurrentSpaceByRootJcid(
            JcidSectionNode,
            "ONENOTE_SECTION_OBJECT_SPACE",
            "No current section object space could be materialized.");
        var section = new OneNoteSection {
            Id = store.Header.FileId,
            Name = string.Empty,
            StorageFormat = store.Header.StorageFormat
        };

        OneNoteRevisionStoreObject? metadata = sectionSpace.GetRoot(2);
        if (metadata?.Jcid.Value == JcidSectionMetadata) {
            section.Name = ReadString(metadata, SectionDisplayName) ?? string.Empty;
            section.Color = OneNoteColorRef.ToColor(ReadUInt32(metadata, NotebookColor));
        }
        foreach (OneNoteRevisionManifest manifest in materializer.GetRevisionChain(sectionSpace.Revision)) {
            section.RevisionList.Add(MapRevision(manifest, manifest == sectionSpace.Revision));
        }

        OneNoteRevisionStoreObject? sectionRoot = sectionSpace.GetRoot(1);
        if (sectionRoot == null || sectionRoot.Jcid.Value != JcidSectionNode) {
            throw OneNoteInput.Invalid("ONENOTE_SECTION_ROOT", "The current root object space does not resolve to a section node.");
        }
        foreach (OneNoteExtendedGuid pageSeriesId in GetReferences(sectionRoot, ElementChildNodes).Distinct()) {
            OneNoteRevisionStoreObject? pageSeries = sectionSpace.GetObject(pageSeriesId);
            if (pageSeries?.Jcid.Value != JcidPageSeriesNode) {
                pageMapping.MarkUnavailable();
                continue;
            }
            foreach (OneNoteExtendedGuid objectSpaceId in GetReferences(pageSeries, ChildGraphSpaceElementNodes)) {
                OneNotePage? page = MapPage(materializer, objectSpaceId, options, pageMapping);
                if (page != null) section.AddPage(page);
                propertySetScope?.ReleaseTracked();
            }
        }
        section.IsContentComplete = !pageMapping.HasUnavailableContent && !pageMapping.HasRepeatedContent;
        if (pageMapping.HasUnavailableContent) {
            section.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_SECTION_PAGE_OMITTED",
                Message = "The section contains page series, current pages, conflicts, or version history that could not be read.",
                Severity = OfficeDiagnosticSeverity.Warning,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        }
        if (pageMapping.HasRepeatedContent) {
            section.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_REPEATED_CONTENT",
                Message = "A page refers to the same content object more than once; the content is kept at its first position only.",
                Severity = OfficeDiagnosticSeverity.Warning,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        }
        if (materializer.UnresolvedExternalFiles > 0) {
            section.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_EXTERNAL_FILE_UNAVAILABLE",
                Message = materializer.UnresolvedExternalFiles.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    + " attachment(s) stored in the section's onefiles folder could not be read or exceed OneNoteLoadOptions.MaxAssetBytes or MaxTotalAssetBytes; set OneNoteLoadOptions.ExternalFileFolder when the folder is elsewhere.",
                Severity = OfficeDiagnosticSeverity.Warning,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        }
        if (materializer.RefusedExternalFiles > 0) {
            section.DiagnosticList.Add(new OneNoteDiagnostic {
                Code = "ONENOTE_EXTERNAL_FILE_REFUSED",
                Message = materializer.RefusedExternalFiles.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    + " attachment file(s) in the section's onefiles folder were not read because they resolve outside that folder"
                    + " or OneNoteLoadOptions.ExternalFilePathFilter refused them.",
                Severity = OfficeDiagnosticSeverity.Warning,
                LossKind = global::OfficeIMO.OfficeConversionLossKind.Omission
            });
        }
        PreserveUnknownObjects(section.UnknownObjectList, sectionSpace);
        section.History = new OneNoteSectionHistory(materializer, options);
        if (options.PreserveUnknownData) {
            section.PreservationState = OneNoteSectionPreservationState.Capture(materializer, sectionSpace, section.Pages);
        }
        return section;
    }

    private static OneNotePage? MapPage(
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteExtendedGuid objectSpaceId,
        OneNoteLoadOptions options,
        PageMappingState pageMapping) {
        return MapPage(materializer, objectSpaceId, null, false, options, pageMapping);
    }

    /// <summary>Maps a page as of an earlier retained revision, without its conflict pages or version history.</summary>
    internal static OneNotePage? MapPageRevision(
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteRevisionManifest revision,
        OneNoteExtendedGuid? contextId,
        OneNoteLoadOptions options) {
        return MapPage(materializer, revision.ObjectSpaceId!, contextId, false, options, new PageMappingState(options), revision);
    }

    private static OneNotePage? MapPage(
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteExtendedGuid objectSpaceId,
        OneNoteExtendedGuid? contextId,
        bool isVersionHistoryPage,
        OneNoteLoadOptions options,
        PageMappingState pageMapping,
        OneNoteRevisionManifest? selectedRevision = null) {
        string pageKey = OneNoteObjectSpaceMaterializer.GetSpaceKey(objectSpaceId, contextId);
        if (!pageMapping.TryEnter(pageKey)) return null;
        try {
            OneNoteMaterializedObjectSpace? space = selectedRevision != null
                ? materializer.MaterializeRevision(selectedRevision)
                : materializer.TryGetSpace(objectSpaceId, contextId);
            OneNoteRevisionStoreObject? manifest = space?.GetRoot(1);
            if (space == null || manifest?.Jcid.Value != JcidPageManifestNode ||
                GetReferences(manifest, ContentChildNodes).Select(space.GetObject)
                    .FirstOrDefault(item => item?.Jcid.Value == JcidPageNode) is not { } pageNode) {
                pageMapping.MarkUnavailable();
                return null;
            }
            OneNoteRevisionStoreObject? metadata = space.GetRoot(2);
            OneNoteRevisionStoreObject? revisionMetadata = space.GetRoot(4);

            var page = new OneNotePage {
                Id = objectSpaceId,
                RevisionContextId = contextId,
                Title = ReadString(metadata, CachedTitleString) ?? ReadString(pageNode, CachedTitleStringFromPage) ?? string.Empty,
                Level = Math.Max(0, unchecked((int)(ReadUInt32(metadata, PageLevel) ?? 1U)) - 1),
                CreatedUtc = ReadFileTime(metadata, TopologyCreationTimestamp),
                LastModifiedUtc = ReadFileTime(revisionMetadata, LastModifiedTimestamp) ?? ReadTime32(pageNode, LastModifiedTime),
                OriginalAuthor = ReadString(pageNode, Author),
                MostRecentAuthor = ReadReferencedAuthor(space, revisionMetadata, AuthorMostRecent),
                IsConflictPage = ReadBoolean(metadata, IsConflictPage) ?? metadata?.Jcid.Value == JcidConflictPageMetadata,
                IsVersionHistoryPage = isVersionHistoryPage,
                IsDeleted = ReadData(metadata, IsDeletedGraphSpaceContent) != null,
                WidthHalfInches = ReadFloat(pageNode, PageWidth),
                HeightHalfInches = ReadFloat(pageNode, PageHeight),
                PageSize = ReadPageSize(pageNode),
                Orientation = ReadPageOrientation(pageNode),
                RightToLeft = ReadBoolean(pageNode, OneNoteSchema.EditRootRtl),
                IsReadOnly = ReadBoolean(pageNode, OneNoteSchema.IsReadOnly),
                ResolveChildCollisions = ReadBoolean(pageNode, OneNoteSchema.LayoutResolveChildCollisions)
            };
            page.Margins.LeftHalfInches = ReadFloat(pageNode, OneNoteSchema.PageMarginLeft);
            page.Margins.RightHalfInches = ReadFloat(pageNode, OneNoteSchema.PageMarginRight);
            page.Margins.TopHalfInches = ReadFloat(pageNode, OneNoteSchema.PageMarginTop);
            page.Margins.BottomHalfInches = ReadFloat(pageNode, OneNoteSchema.PageMarginBottom);
            page.Margins.OriginXHalfInches = ReadFloat(pageNode, OneNoteSchema.PageMarginOriginX);
            page.Margins.OriginYHalfInches = ReadFloat(pageNode, OneNoteSchema.PageMarginOriginY);
            page.PreservationIds.ManifestId = manifest.Id;
            page.PreservationIds.MetadataId = metadata?.Id;
            if (ReadData(metadata, OneNoteSchema.NotebookManagementEntityGuid) is { Length: 16 } managementId) page.PreservationIds.HyperlinkId = new Guid(managementId);
            page.PreservationIds.RevisionMetadataId = revisionMetadata?.Id;
            page.PreservationIds.PageNodeId = pageNode.Id;
            CaptureTitleIds(page, space, pageNode);
            foreach (OneNoteRevisionManifest revision in materializer.GetRevisionChain(space.Revision)) {
                page.RevisionList.Add(MapRevision(revision, revision == space.Revision));
            }

            var placed = new PlacedObjects();
            foreach (OneNoteExtendedGuid childId in GetReferences(pageNode, ElementChildNodes)) {
                OneNoteElement? element = BuildElement(space, childId, materializer, options, 0, placed);
                if (element is OneNoteOutline outline && !outline.IsOutlineElementWrapper) page.OutlineList.Add(outline);
                else if (element != null) page.DirectContentList.Add(element);
            }
            ApplyInkRecognition(page, ReadInkRecognition(space, pageNode));

            bool titleRepeats = false;
            if (string.IsNullOrWhiteSpace(page.Title)) {
                foreach (OneNoteExtendedGuid titleId in GetReferences(pageNode, StructureElementChildNodes)) {
                    OneNoteRevisionStoreObject? title = space.GetObject(titleId);
                    if (title?.Jcid.Value != JcidTitleNode) continue;
                    // The first title outline holds the title text; the outlines after it hold the page date and time.
                    var placedInTitle = new PlacedObjects();
                    page.Title = string.Join(" ", GetReferences(title, ElementChildNodes).Take(1)
                        .Select(id => BuildElement(space, id, materializer, options, 0, placedInTitle))
                        .Where(element => element != null)
                        .SelectMany(EnumerateText)
                        .Where(text => !string.IsNullOrWhiteSpace(text))).Trim();
                    titleRepeats |= placedInTitle.HasRepeats;
                }
            }
            if (placed.HasRepeats || titleRepeats) pageMapping.MarkRepeatedContent();

            PreserveUnknownObjects(page.UnknownObjectList, space);
            if (selectedRevision != null) return page;
            foreach (OneNoteExtendedGuid conflictSpaceId in GetReferences(manifest, ChildGraphSpaceElementNodes)) {
                OneNotePage? conflict = MapPage(materializer, conflictSpaceId, options, pageMapping);
                if (conflict != null) {
                    conflict.IsConflictPage = true;
                    page.ConflictPageList.Add(conflict);
                }
            }
            if (!isVersionHistoryPage) MapVersionHistory(page, materializer, objectSpaceId, manifest, metadata, options, pageMapping);
            return page;
        } finally {
            pageMapping.Exit(pageKey);
        }
    }

    private static OneNoteElement? BuildElement(
        OneNoteMaterializedObjectSpace space,
        OneNoteExtendedGuid id,
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteLoadOptions options,
        int depth,
        PlacedObjects placed) {
        if (depth >= options.MaxPropertySetDepth || !placed.TryPlace(id)) return null;
        OneNoteRevisionStoreObject? item = space.GetObject(id);
        if (item == null) return null;
        switch (item.Jcid.Value) {
            case JcidOutlineNode:
            case JcidOutlineGroup: {
                var outline = new OneNoteOutline { Id = id, Layout = ReadLayout(item), ListSpacingHalfInches = ReadFloat(item, OneNoteSchema.ListSpacingMu) };
                ReadIndentDistances(item, outline.IndentDistancesHalfInches);
                foreach (OneNoteExtendedGuid childId in GetReferences(item, ElementChildNodes)) {
                    OneNoteElement? child = BuildElement(space, childId, materializer, options, depth + 1, placed);
                    if (child != null) outline.ChildList.Add(child);
                }
                return outline;
            }
            case JcidOutlineElementNode:
                return BuildOutlineElement(space, item, materializer, options, depth, placed);
            case JcidRichTextNode:
                return BuildParagraph(space, item, options);
            case JcidImageNode:
                return BuildImage(space, item, materializer);
            case JcidEmbeddedFileNode:
                return BuildEmbeddedFile(space, item, materializer);
            case JcidTableNode:
                return BuildTable(space, item, materializer, options, depth, placed);
            case OneNoteSchema.JcidInkContainer:
                return BuildInk(space, item, options, depth, placed);
            default:
                return null;
        }
    }

    private static OneNoteElement BuildOutlineElement(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject item,
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteLoadOptions options,
        int depth,
        PlacedObjects placed) {
        OneNoteElement? primary = GetReferences(item, ContentChildNodes)
            .Select(id => BuildElement(space, id, materializer, options, depth + 1, placed))
            .FirstOrDefault(element => element != null);
        OneNoteParagraph paragraph = primary as OneNoteParagraph ?? new OneNoteParagraph();
        paragraph.Id = item.Id;
        paragraph.Layout = ReadLayout(item);
        paragraph.Author = ReadReferencedAuthorMetadata(space, item, AuthorMostRecent) ??
            ReadReferencedAuthorMetadata(space, item, AuthorOriginal);
        paragraph.List = BuildListInfo(space, item);
        foreach (OneNoteExtendedGuid childId in GetReferences(item, ElementChildNodes)) {
            OneNoteElement? child = BuildElement(space, childId, materializer, options, depth + 1, placed);
            if (child != null) paragraph.ChildList.Add(child);
        }
        if (primary != null && !(primary is OneNoteParagraph)) {
            var wrapper = new OneNoteOutline {
                Id = item.Id,
                Layout = paragraph.Layout,
                Author = paragraph.Author,
                IsOutlineElementWrapper = true,
                WrapperList = paragraph.List
            };
            wrapper.ChildList.Add(primary);
            foreach (OneNoteElement child in paragraph.Children) wrapper.ChildList.Add(child);
            ApplyTags(wrapper, item, space);
            return wrapper;
        }
        return paragraph;
    }

    private static OneNoteParagraph BuildParagraph(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject item,
        OneNoteLoadOptions options) {
        string text = ReadString(item, RichEditTextUnicode) ?? ReadSingleByteString(item, TextExtendedAscii) ?? string.Empty;
        var paragraph = new OneNoteParagraph { Id = item.Id, ContentObjectId = item.Id, Layout = ReadLayout(item) };
        IReadOnlyList<uint> boundaries = ReadUInt32Array(item, TextRunIndex);
        IReadOnlyList<OneNoteExtendedGuid> styles = GetReferences(item, TextRunFormatting);
        int start = 0;
        int runCount = Math.Max(1, boundaries.Count + 1);
        for (int index = 0; index < runCount; index++) {
            int end = index < boundaries.Count ? ClampTextRunBoundary(boundaries[index], text.Length) : text.Length;
            if (end < start) end = start;
            var run = new OneNoteTextRun { Text = text.Substring(start, end - start) };
            if (index < styles.Count) ApplyTextStyle(run, space.GetObject(styles[index]));
            paragraph.RunList.Add(run);
            start = end;
        }
        if (paragraph.Runs.Count == 0) paragraph.RunList.Add(new OneNoteTextRun { Text = text });
        IReadOnlyList<OneNotePropertySet> mathDescriptors = FindProperty(item.PropertySet, OneNoteSchema.MathInlineObjects)?.ChildPropertySets ?? Array.Empty<OneNotePropertySet>();
        for (int index = 0; index < paragraph.Runs.Count && index < mathDescriptors.Count; index++) {
            paragraph.Runs[index].MathDescriptor = ReadMathDescriptor(mathDescriptors[index]);
        }
        CollapseInlineMathRuns(paragraph, options.MaxPropertySetDepth);

        OneNoteRevisionStoreObject? paragraphStyle = GetReferences(item, ParagraphStyle).Select(space.GetObject).FirstOrDefault(style => style != null);
        if (paragraphStyle != null) {
            paragraph.Style.ObjectId = paragraphStyle.Id;
            paragraph.Style.StyleId = ReadString(paragraphStyle, ParagraphStyleId);
            uint? alignment = ReadUInt32(paragraphStyle, ParagraphAlignment);
            if (alignment.HasValue && alignment.Value <= 3) paragraph.Style.Alignment = (OfficeAlignment)alignment.Value;
            paragraph.Style.SpaceBeforeHalfInches = ReadFloat(paragraphStyle, ParagraphSpaceBefore);
            paragraph.Style.SpaceAfterHalfInches = ReadFloat(paragraphStyle, ParagraphSpaceAfter);
            paragraph.Style.ExactLineSpacingHalfInches = ReadFloat(paragraphStyle, ParagraphLineSpacingExact);
        }
        ApplyTags(paragraph, item, space);
        return paragraph;
    }

    private static OneNoteBinaryElement BuildEmbeddedFile(OneNoteMaterializedObjectSpace space, OneNoteRevisionStoreObject item, OneNoteObjectSpaceMaterializer materializer) {
        OneNoteBinaryElement embedded = CreateEmbeddedElement(item);
        OneNoteRevisionStoreObject? binary = GetReferences(item, EmbeddedFileContainer).Select(space.GetObject).FirstOrDefault(value => value != null);
        PopulateBinaryPayload(embedded, binary, materializer);
        if (embedded is OneNoteEmbeddedFile file) {
            OneNoteRevisionStoreObject? picture = GetReferences(item, PictureContainer).Select(space.GetObject).FirstOrDefault(value => value != null);
            if (picture != null) {
                var icon = new OneNoteImage();
                PopulateBinaryPayload(icon, picture, materializer);
                if (icon.Bytes != null) {
                    icon.MediaType = ResolveMediaType("icon." + (icon.PayloadFileExtension ?? string.Empty).TrimStart('.'));
                    file.Icon = icon;
                }
            }
        }
        ApplyTags(embedded, item, space);
        return embedded;
    }

    internal static OneNoteBinaryElement CreateEmbeddedElement(OneNoteRevisionStoreObject item) {
        string? fileName = ReadString(item, EmbeddedFileName);
        string? sourcePath = ReadString(item, SourceFilePath);
        uint? recordingKind = ReadUInt32(item, IRecordMedia);
        Guid? recordingId = ReadGuidData(item, AudioRecordingGuid);
        OneNoteBinaryElement result;
        if (recordingKind == 1 || recordingKind == 2 || recordingId.HasValue) {
            uint? durationMilliseconds = ReadUInt32(item, AudioRecordingDuration);
            result = new OneNoteMedia {
                RecordingKind = recordingKind == 1 ? OneNoteMediaKind.Audio :
                    recordingKind == 2 ? OneNoteMediaKind.Video : OneNoteMediaKind.Unknown,
                RecordingId = recordingId,
                Duration = durationMilliseconds.HasValue ? TimeSpan.FromMilliseconds(durationMilliseconds.Value) : (TimeSpan?)null,
                SourcePath = sourcePath
            };
        } else {
            result = new OneNoteEmbeddedFile { SourcePath = sourcePath };
        }
        result.Id = item.Id;
        result.FileName = fileName;
        result.MediaType = ResolveMediaType(fileName);
        result.Layout = ReadLayout(item);
        return result;
    }

    private static Guid? ReadGuidData(OneNoteRevisionStoreObject item, uint propertyId) {
        byte[]? data = ReadData(item, propertyId);
        return data != null && data.Length == 16 ? new Guid(data) : (Guid?)null;
    }

    private static string? ResolveMediaType(string? fileName) {
        switch (Path.GetExtension(fileName ?? string.Empty).ToLowerInvariant()) {
            case ".png": return "image/png";
            case ".jpg":
            case ".jpeg": return "image/jpeg";
            case ".gif": return "image/gif";
            case ".webp": return "image/webp";
            case ".bmp": return "image/bmp";
            case ".tif":
            case ".tiff": return "image/tiff";
            case ".svg": return "image/svg+xml";
            case ".mp3": return "audio/mpeg";
            case ".wav": return "audio/wav";
            case ".wma": return "audio/x-ms-wma";
            case ".wmv": return "video/x-ms-wmv";
            case ".avi": return "video/x-msvideo";
            case ".mpg":
            case ".mpeg": return "video/mpeg";
            case ".mp4": return "video/mp4";
            case ".pdf": return "application/pdf";
            case ".docx": return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
            case ".xlsx": return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
            case ".pptx": return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
            default: return null;
        }
    }

    private static OneNoteTable BuildTable(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject item,
        OneNoteObjectSpaceMaterializer materializer,
        OneNoteLoadOptions options,
        int depth,
        PlacedObjects placed) {
        var table = new OneNoteTable {
            Id = item.Id,
            BordersVisible = ReadBoolean(item, TableBordersVisible) ?? false,
            Layout = ReadLayout(item)
        };
        byte[]? widths = ReadData(item, TableColumnWidths);
        if (widths != null && widths.Length > 0) {
            int count = Math.Min(widths[0], (byte)((widths.Length - 1) / 4));
            for (int index = 0; index < count; index++) table.ColumnWidthsHalfInches.Add(BitConverter.ToSingle(widths, 1 + index * 4));
        }
        ReadLockedColumns(item, table.LockedColumnList);
        foreach (OneNoteExtendedGuid rowId in GetReferences(item, ElementChildNodes)) {
            OneNoteRevisionStoreObject? rowObject = space.GetObject(rowId);
            if (rowObject?.Jcid.Value != JcidTableRowNode || !placed.TryPlace(rowId)) continue;
            var row = new OneNoteTableRow { ObjectId = rowObject.Id };
            foreach (OneNoteExtendedGuid cellId in GetReferences(rowObject, ElementChildNodes)) {
                OneNoteRevisionStoreObject? cellObject = space.GetObject(cellId);
                if (cellObject?.Jcid.Value != JcidTableCellNode || !placed.TryPlace(cellId)) continue;
                var cell = new OneNoteTableCell { ObjectId = cellObject.Id, ShadingColor = OneNoteColorRef.ToColor(ReadUInt32(cellObject, CellShadingColor)) };
                ReadIndentDistances(cellObject, cell.IndentDistancesHalfInches);
                foreach (OneNoteExtendedGuid contentId in GetReferences(cellObject, ElementChildNodes)) {
                    OneNoteElement? content = BuildElement(space, contentId, materializer, options, depth + 1, placed);
                    if (content != null) cell.ContentList.Add(content);
                }
                row.CellList.Add(cell);
            }
            table.RowList.Add(row);
        }
        ApplyTags(table, item, space);
        return table;
    }

    private static void PopulateBinaryPayload(
        OneNoteBinaryElement target,
        OneNoteRevisionStoreObject? binary,
        OneNoteObjectSpaceMaterializer materializer) {
        if (binary == null) return;
        target.PayloadObjectId = binary.Id;
        target.PayloadFileExtension = binary.FileExtension;
        if (materializer.TryResolveFileData(binary, out Guid fileDataId, out OneNoteBinaryPayload? payload)) {
            target.PayloadFileDataId = fileDataId;
            target.Bytes = payload;
        }
    }

    internal static void ApplyTextStyle(OneNoteTextRun target, OneNoteRevisionStoreObject? style) {
        if (style == null) return;
        target.StyleObjectId = style.Id;
        target.Style.Bold = ReadBoolean(style, Bold);
        target.Style.Italic = ReadBoolean(style, Italic);
        target.Style.Underline = ReadBoolean(style, Underline);
        target.Style.Strikethrough = ReadBoolean(style, Strikethrough);
        target.Style.Superscript = ReadBoolean(style, Superscript);
        target.Style.Subscript = ReadBoolean(style, Subscript);
        target.Style.FontFamily = ReadString(style, Font);
        ushort? fontSize = ReadUInt16(style, FontSize);
        if (fontSize.HasValue) target.Style.FontSizePoints = fontSize.Value / 2.0;
        target.Style.Color = OneNoteColorRef.ToColor(ReadUInt32(style, FontColor));
        target.Style.HighlightColor = OneNoteColorRef.ToColor(ReadUInt32(style, Highlight));
        target.Style.LanguageId = ReadUInt32(style, OneNoteSchema.LanguageId);
        target.Style.IsMath = ReadBoolean(style, MathFormatting);
        target.Style.Hidden = ReadBoolean(style, OneNoteSchema.Hidden);
        target.HyperlinkProtected = ReadBoolean(style, HyperlinkProtected) ?? false;
        if (ReadBoolean(style, Hyperlink) == true || target.HyperlinkProtected) {
            target.Hyperlink = ReadString(style, HyperlinkUrl);
        }
    }

    private static void CaptureTitleIds(OneNotePage page, OneNoteMaterializedObjectSpace space, OneNoteRevisionStoreObject pageNode) {
        OneNoteRevisionStoreObject? title = GetReferences(pageNode, StructureElementChildNodes)
            .Select(space.GetObject)
            .FirstOrDefault(item => item?.Jcid.Value == JcidTitleNode);
        if (title == null) return;
        page.PreservationIds.TitleNodeId = title.Id;
        OneNoteRevisionStoreObject? outline = GetReferences(title, ElementChildNodes).Select(space.GetObject).FirstOrDefault();
        page.PreservationIds.TitleOutlineId = outline?.Id;
        OneNoteRevisionStoreObject? element = GetReferences(outline, ElementChildNodes).Select(space.GetObject).FirstOrDefault();
        page.PreservationIds.TitleElementId = element?.Id;
        OneNoteRevisionStoreObject? text = GetReferences(element, ContentChildNodes).Select(space.GetObject).FirstOrDefault();
        page.PreservationIds.TitleTextId = text?.Id;
    }

    internal static OneNoteRevision MapRevision(OneNoteRevisionManifest source, bool current) {
        return new OneNoteRevision {
            Id = source.Id,
            BaseRevisionId = source.DependencyId,
            IsCurrent = current,
            IsVersionHistory = source.ContextId != null
        };
    }

    private static void PreserveUnknownObjects(IList<OneNoteOpaqueObject> target, OneNoteMaterializedObjectSpace space) {
        int ordinal = 0;
        foreach (OneNoteRevisionStoreObject item in space.Objects) {
            if (!IsKnownJcid(item.Jcid)) target.Add(CreateOpaqueObject(item, ordinal));
            ordinal++;
        }
    }

    internal static OneNoteOpaqueObject CreateOpaqueObject(OneNoteRevisionStoreObject item, int ordinal) {
        var result = new OneNoteOpaqueObject {
            Id = item.Id,
            Jcid = item.Jcid.Value,
            Ordinal = ordinal
        };
        byte[]? rawPropertyData = item.CopyRawPropertyBytes();
        if (rawPropertyData != null) result.SetOwnedRawData(rawPropertyData);
        if (item.PropertySet != null) {
            foreach (OneNotePropertyValue property in item.PropertySet.Properties) {
                var opaque = new OneNoteOpaqueProperty {
                    PropertyId = property.RawPropertyId,
                    ValueType = MapOpaqueValueType(property.Type),
                    Ordinal = property.Ordinal,
                    BooleanValue = property.BooleanValue,
                    ScalarValue = property.ScalarValue
                };
                if (property.TryGetDataBytes(out byte[] data, out int offset, out int count)) {
                    var copy = new byte[count];
                    Buffer.BlockCopy(data, offset, copy, 0, count);
                    opaque.SetOwnedRawData(copy);
                }
                foreach (OneNoteExtendedGuid reference in property.ReferencedIds) opaque.ReferencedIdList.Add(reference);
                result.PropertyList.Add(opaque);
            }
        }
        return result;
    }

    private static OneNotePropertyValueType MapOpaqueValueType(OneNotePropertyType type) {
        switch (type) {
            case OneNotePropertyType.NoData: return OneNotePropertyValueType.NoData;
            case OneNotePropertyType.Boolean: return OneNotePropertyValueType.Boolean;
            case OneNotePropertyType.Byte: return OneNotePropertyValueType.Byte;
            case OneNotePropertyType.UInt16: return OneNotePropertyValueType.UInt16;
            case OneNotePropertyType.UInt32: return OneNotePropertyValueType.UInt32;
            case OneNotePropertyType.UInt64: return OneNotePropertyValueType.UInt64;
            case OneNotePropertyType.LengthPrefixedData: return OneNotePropertyValueType.Blob;
            case OneNotePropertyType.ObjectId: return OneNotePropertyValueType.ObjectId;
            case OneNotePropertyType.ObjectIdArray: return OneNotePropertyValueType.ObjectIdArray;
            case OneNotePropertyType.ObjectSpaceId: return OneNotePropertyValueType.ObjectSpaceId;
            case OneNotePropertyType.ObjectSpaceIdArray: return OneNotePropertyValueType.ObjectSpaceIdArray;
            case OneNotePropertyType.ContextId: return OneNotePropertyValueType.ContextId;
            case OneNotePropertyType.ContextIdArray: return OneNotePropertyValueType.ContextIdArray;
            case OneNotePropertyType.PropertySet: return OneNotePropertyValueType.PropertySet;
            case OneNotePropertyType.PropertySetArray: return OneNotePropertyValueType.PropertySetArray;
            default: return OneNotePropertyValueType.Unknown;
        }
    }

    internal static bool IsKnownJcid(OneNoteJcid jcid) {
        if (jcid.IsFileData) return true;
        switch (jcid.Value) {
            case 0x00120001:
            case 0x00020001:
            case JcidSectionNode:
            case JcidPageSeriesNode:
            case JcidPageNode:
            case JcidOutlineNode:
            case JcidOutlineElementNode:
            case JcidRichTextNode:
            case JcidImageNode:
            case JcidNumberListNode:
            case JcidOutlineGroup:
            case JcidTableNode:
            case JcidTableRowNode:
            case JcidTableCellNode:
            case JcidTitleNode:
            case JcidPageMetadata:
            case JcidSectionMetadata:
            case JcidEmbeddedFileNode:
            case JcidPageManifestNode:
            case JcidConflictPageMetadata:
            case JcidVersionHistoryContent:
            case JcidVersionProxy:
            case 0x00120043:
            case JcidRevisionMetadata:
            case 0x00020046:
            case 0x0012004D:
            case OneNoteSchema.JcidInkContainer:
            case OneNoteSchema.JcidInkDataNode:
            case OneNoteSchema.JcidInkStrokeNode:
            case OneNoteSchema.JcidStrokePropertiesNode:
            case OneNoteSchema.JcidRecognizedTextRoot:
            case OneNoteSchema.JcidRecognizedTextLine:
            case OneNoteSchema.JcidRecognizedTextBlock:
            case OneNoteSchema.JcidRecognizedTextWord:
                return true;
            default:
                return false;
        }
    }

    private static IEnumerable<string> EnumerateText(OneNoteElement? element) {
        if (element is OneNoteParagraph paragraph) {
            foreach (OneNoteTextRun run in paragraph.Runs) yield return run.Text;
            foreach (OneNoteElement child in paragraph.Children) {
                foreach (string text in EnumerateText(child)) yield return text;
            }
        } else if (element is OneNoteOutline outline) {
            foreach (OneNoteElement child in outline.Children) {
                foreach (string text in EnumerateText(child)) yield return text;
            }
        } else if (element is OneNoteTable table) {
            foreach (OneNoteTableRow row in table.Rows)
            foreach (OneNoteTableCell cell in row.Cells)
            foreach (OneNoteElement child in cell.Content)
            foreach (string text in EnumerateText(child)) yield return text;
        }
    }

    private static string? ReadReferencedAuthor(OneNoteMaterializedObjectSpace space, OneNoteRevisionStoreObject? item, uint propertyId) {
        return ReadReferencedAuthorMetadata(space, item, propertyId)?.Name;
    }

    private static OneNoteAuthor? ReadReferencedAuthorMetadata(
        OneNoteMaterializedObjectSpace space,
        OneNoteRevisionStoreObject? item,
        uint propertyId) {
        OneNoteRevisionStoreObject? author = GetReferences(item, propertyId)
            .Select(space.GetObject)
            .FirstOrDefault(value => value?.Jcid.Value == JcidAuthor);
        return author == null
            ? null
            : new OneNoteAuthor { ObjectId = author.Id, Name = ReadString(author, Author) };
    }

    internal static IReadOnlyList<OneNoteExtendedGuid> GetReferences(OneNoteRevisionStoreObject? item, uint propertyId) {
        return FindProperty(item?.PropertySet, propertyId)?.ReferencedIds ?? Array.Empty<OneNoteExtendedGuid>();
    }

    internal static string? ReadString(OneNoteRevisionStoreObject? item, uint propertyId) {
        OneNotePropertyValue? property = FindProperty(item?.PropertySet, propertyId);
        return property?.ReadUnicodeText();
    }

    private static string? ReadSingleByteString(OneNoteRevisionStoreObject? item, uint propertyId) {
        byte[]? data = ReadData(item, propertyId);
        if (data == null || data.Length == 0) return null;
        var characters = new char[data.Length];
        for (int index = 0; index < data.Length; index++) characters[index] = (char)data[index];
        return new string(characters).TrimEnd('\0');
    }

    internal static byte[]? ReadData(OneNoteRevisionStoreObject? item, uint propertyId) {
        OneNotePropertyValue? property = FindProperty(item?.PropertySet, propertyId);
        if (property == null || !property.TryGetDataBytes(out byte[] data, out int offset, out int count)) return null;
        var copy = new byte[count];
        Buffer.BlockCopy(data, offset, copy, 0, count);
        return copy;
    }

    internal static bool? ReadBoolean(OneNoteRevisionStoreObject? item, uint propertyId) {
        return FindProperty(item?.PropertySet, propertyId)?.BooleanValue;
    }

    internal static uint? ReadUInt32(OneNoteRevisionStoreObject? item, uint propertyId) {
        ulong? value = FindProperty(item?.PropertySet, propertyId)?.ScalarValue;
        return value.HasValue ? (uint)value.Value : null;
    }

    private static ushort? ReadUInt16(OneNoteRevisionStoreObject? item, uint propertyId) {
        ulong? value = FindProperty(item?.PropertySet, propertyId)?.ScalarValue;
        return value.HasValue ? (ushort)value.Value : null;
    }

    private static double? ReadFloat(OneNoteRevisionStoreObject? item, uint propertyId) {
        OneNotePropertyValue? property = FindProperty(item?.PropertySet, propertyId);
        if (property == null || !property.TryGetDataBytes(out byte[] data, out int offset, out int count)) return null;
        if (count != 4) return null;
        float value = BitConverter.ToSingle(data, offset);
        return float.IsNaN(value) || float.IsInfinity(value) ? null : value;
    }

    private static IReadOnlyList<uint> ReadUInt32Array(OneNoteRevisionStoreObject? item, uint propertyId) {
        byte[]? data = ReadData(item, propertyId);
        if (data == null || data.Length % 4 != 0) return Array.Empty<uint>();
        var values = new uint[data.Length / 4];
        for (int index = 0; index < values.Length; index++) values[index] = OneNoteBinary.ReadUInt32(data, index * 4);
        return values;
    }

    private static DateTime? ReadFileTime(OneNoteRevisionStoreObject? item, uint propertyId) {
        ulong? value = FindProperty(item?.PropertySet, propertyId)?.ScalarValue;
        if (!value.HasValue || value.Value == 0 || value.Value > long.MaxValue) return null;
        try { return DateTime.FromFileTimeUtc((long)value.Value); } catch (ArgumentOutOfRangeException) { return null; }
    }

    internal static OneNotePropertyValue? FindProperty(OneNotePropertySet? set, uint propertyId) {
        uint normalized = propertyId & 0x7FFFFFFFU;
        return set?.FindNormalized(normalized);
    }

    private static DateTime? ReadTime32(OneNoteRevisionStoreObject? item, uint propertyId) {
        uint? value = ReadUInt32(item, propertyId);
        return value.HasValue ? new DateTime(1980, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(value.Value) : (DateTime?)null;
    }

}
