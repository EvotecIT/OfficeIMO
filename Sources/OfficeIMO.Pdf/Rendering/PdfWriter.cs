using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    public static byte[] Write(PdfDocument doc, IEnumerable<IPdfBlock> blocks, PdfCreateOptions opts, string? title, string? author, string? subject, string? keywords) {
        return Write(doc, blocks, opts, title, author, subject, keywords, System.Threading.CancellationToken.None);
    }

    internal static byte[] Write(
        PdfDocument doc,
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions opts,
        string? title,
        string? author,
        string? subject,
        string? keywords,
        System.Threading.CancellationToken cancellationToken) =>
        Write(doc, blocks, opts, title, author, subject, keywords, cancellationToken, out _);

    internal static byte[] Write(
        PdfDocument doc,
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions opts,
        string? title,
        string? author,
        string? subject,
        string? keywords,
        System.Threading.CancellationToken cancellationToken,
        out int pageCount) {
        byte[] bytes = WriteCore(doc, blocks, opts, title, author, subject, keywords, outputStream: null, cancellationToken, out _, out _, out pageCount, out _)!;
        PdfComplianceValidator.ValidateGeneratedArtifact(opts, bytes, cancellationToken: cancellationToken);
        return bytes;
    }

    internal static (byte[] Bytes, PdfGeneratedDocumentComplianceEvidence ComplianceEvidence) WriteComplianceArtifact(
        PdfDocument doc,
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions opts,
        string? title,
        string? author,
        string? subject,
        string? keywords) {
        byte[] bytes = WriteCore(
            doc,
            blocks,
            opts,
            title,
            author,
            subject,
            keywords,
            outputStream: null,
            System.Threading.CancellationToken.None,
            out _,
            out PdfGeneratedDocumentComplianceEvidence complianceEvidence,
            out _,
            out _)!;
        PdfComplianceValidator.ValidateGeneratedArtifact(opts, bytes);
        return (bytes, complianceEvidence);
    }

    public static long Write(Stream destination, PdfDocument doc, IEnumerable<IPdfBlock> blocks, PdfCreateOptions opts, string? title, string? author, string? subject, string? keywords) {
        return Write(destination, doc, blocks, opts, title, author, subject, keywords, System.Threading.CancellationToken.None, out _, out _);
    }

    internal static long Write(
        Stream destination,
        PdfDocument doc,
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions opts,
        string? title,
        string? author,
        string? subject,
        string? keywords,
        System.Threading.CancellationToken cancellationToken,
        out int pageCount,
        out PdfSerializationReport serializationReport,
        IEnumerable<PageBlock>? preparedPages = null, Action<int, string>? missingDestination = null,
        Func<string, string?>? resolveMissingDestination = null) {
        Guard.NotNull(destination, nameof(destination));
        if (PdfComplianceValidator.RequiresExactArtifactValidation(opts)) {
            byte[] exactArtifact = WriteCore(
                doc,
                blocks,
                opts,
                title,
                author,
                subject,
                keywords,
                outputStream: null,
                cancellationToken,
                out _,
                out _,
                out pageCount,
                out serializationReport, preparedPages, missingDestination, resolveMissingDestination)!;
            PdfComplianceValidator.ValidateGeneratedArtifact(opts, exactArtifact, cancellationToken: cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            destination.Write(exactArtifact, 0, exactArtifact.Length);
            return exactArtifact.LongLength;
        }
        WriteCore(doc, blocks, opts, title, author, subject, keywords, destination, cancellationToken,
            out long bytesWritten, out _, out pageCount, out serializationReport, preparedPages, missingDestination, resolveMissingDestination);
        return bytesWritten;
    }

    private static byte[]? WriteCore(
        PdfDocument doc,
        IEnumerable<IPdfBlock> blocks,
        PdfCreateOptions opts,
        string? title,
        string? author,
        string? subject,
        string? keywords,
        Stream? outputStream,
        System.Threading.CancellationToken cancellationToken,
        out long bytesWritten,
        out PdfGeneratedDocumentComplianceEvidence complianceEvidence,
        out int pageCount,
        out PdfSerializationReport serializationReport,
        IEnumerable<PageBlock>? preparedPages = null, Action<int, string>? missingDestination = null,
        Func<string, string?>? resolveMissingDestination = null) {
        cancellationToken.ThrowIfCancellationRequested();
        using var themeColors = PdfThemeColors.Use(opts.Theme);
        opts.Validate();
        if (preparedPages == null) ApplyDefaultFontEmbedding(blocks, opts);
        else opts.ApplyDefaultFontEmbedding();
        opts.ResetEmbeddedFontProgramUsage();

        // Layout blocks into pages and create per-page content streams.
        using var generatedSectionLayout = doc.BeginGeneratedSectionLayout();
        using var layout = preparedPages == null
            ? LayoutCheckedBlocks(doc, blocks, opts, cancellationToken)
            : LayoutPreparedPages(preparedPages, opts, cancellationToken);
        pageCount = layout.Pages.Count;
        SeparateScopedFormFieldNames(layout.Pages);
        foreach (LayoutResult.Page page in layout.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            CoalescePositionedRadioButtonFields(page.FormFields);
        }
        ValidateNamedDestinationLinks(layout.Pages, missingDestination, resolveMissingDestination, opts.PageMarkNavigation, cancellationToken);
        ValidateUriActionLinks(layout.Pages, opts);
        ValidateGeneratedFormFieldNames(layout.Pages);
        System.Collections.Generic.Dictionary<string, string> positionedRadioValues = ResolvePositionedRadioButtonValues(
            layout.Pages.SelectMany(page => page.FormFields));
        ValidateEmittedAssociatedFiles(layout, opts, cancellationToken);
        complianceEvidence = CollectGeneratedComplianceEvidence(layout, opts);
        var runningTextFontUsages = new List<PdfGeneratedFontComplianceEvidence>();
        opts.ReportNonEmbeddedStandardFonts(complianceEvidence.FontUsages);
        PdfComplianceValidator.ValidateGeneratedDocument(opts, title, complianceEvidence);
        PdfFileVersion serializationFileVersion = complianceEvidence.EffectiveFileVersion ?? opts.FileVersion;
        ValidateAssociatedFileMetadata(opts, serializationFileVersion);

        // Build indirect objects through either the bounded replay store or the opt-in one-pass object writer.
        bool finalArtifactBuffered = outputStream == null;
        PdfChunkedOutputStream? forwardBuffer = null;
        PdfForwardOnlyObjectStore? forwardOnlyObjects = null;
        if (opts.ObjectSerializationMode == PdfObjectSerializationMode.ForwardOnly) {
            if (serializationFileVersion < PdfFileVersion.Pdf17) {
                throw new InvalidOperationException("Forward-only PDF object serialization requires PdfOptions.FileVersion to be PDF 1.7 or newer.");
            }
            if (opts.EncryptionSnapshot != null) {
                throw new InvalidOperationException("Forward-only PDF object serialization does not support Standard Security encryption.");
            }
            if (outputStream == null) {
                forwardBuffer = new PdfChunkedOutputStream();
                outputStream = opts.MaxGeneratedOutputBytes.HasValue
                    ? new PdfBoundedWriteStream(forwardBuffer, opts.MaxGeneratedOutputBytes,
                        "Generated PDF exceeds the configured output byte limit.")
                    : forwardBuffer;
            } else if (opts.MaxGeneratedOutputBytes.HasValue) {
                outputStream = new PdfBoundedWriteStream(outputStream, opts.MaxGeneratedOutputBytes,
                    "Generated PDF exceeds the configured output byte limit.");
            }
            forwardOnlyObjects = new PdfForwardOnlyObjectStore(
                outputStream, serializationFileVersion, opts.ResolveFileForm(serializationFileVersion), cancellationToken);
        }
        using IPdfObjectStore objects = (IPdfObjectStore?)forwardOnlyObjects
            ?? new PdfObjectStore(opts.ObjectBufferMemoryLimitBytes);

        // Reserve IDs (1-based). We'll assign as we add to `objects`.
        int infoId = 0, catalogId = 0;
        int pagesId = ReserveObject(objects);
        bool markInfo = opts.TaggedStructureMode == PdfTaggedStructureMode.CatalogMarkers;
        bool structuredDestinations = markInfo && serializationFileVersion >= PdfFileVersion.Pdf20;
        int structTreeRootId = markInfo ? ReserveObject(objects) : 0;
        var pageIds = new List<int>();
        var formFieldIds = new List<int>();

        // Collect fonts used across pages
        // Embedded faces are keyed by their font bytes, not by mapping instance, so sections that register the same
        // installed family share one subset instead of writing one per section.
        var fontObjectIds = new Dictionary<(PdfStandardFont Font, byte[]? EmbeddedFontData, string? EmbeddedFontName, bool IncludeToUnicode, int ShapingContextId), int>();
        var shapingContexts = new List<(PdfTextShapingMode Mode, IOfficeTextShapingProvider? Provider, string? Language, OfficeIMO.Drawing.OfficeTextFeatureSettings Features)>();
        var namedFontObjectIds = new Dictionary<PdfCreateOptions, Dictionary<PdfNamedFontFace, int>>();
        var formHelveticaFontIds = new Dictionary<PdfCreateOptions, int>();
        var printColorTransforms = new Dictionary<PdfCreateOptions, PdfPrintColorTransform?>();
        var pendingFontObjects = new List<(int ObjectId, PdfStandardFont Font, PdfCreateOptions Options)>();
        var pendingFontOptions = new Dictionary<int, List<PdfCreateOptions>>();
        // Slots backed by the bytes another slot already embeds keep their own font dictionaries, so readers
        // still see each style's name, and point at the owner's single embedded program.
        var pendingFontAliases = new List<(int ObjectId, int OwnerId, PdfStandardFont Font, PdfCreateOptions Options)>();
        var fontAliasOwners = new Dictionary<int, int>();
        var materializedTrueTypeFonts = new Dictionary<int, (PdfTrueTypeFontProgram Program, int FontFileId, int CidToGlyphMapId, int ToUnicodeId)>();
        var pendingNamedFontObjects = new List<(int ObjectId, PdfNamedFontFace Font, PdfCreateOptions Options)>();
        var pendingNamedFontOptions = new Dictionary<int, List<PdfCreateOptions>>();
        // A standard slot and a named family can resolve to the same installed face; both then share one subset.
        var trueTypeFontObjectsByData = new Dictionary<(byte[] Data, int ShapingContextId), int>();
        var sharedFontUsageSources = new Dictionary<int, List<Func<PdfTrueTypeFontProgram?>>>();
        static bool IsTrueTypeData(byte[]? data) => data != null && !(data.Length >= 4 && data[0] == 0x4F && data[1] == 0x54 && data[2] == 0x54 && data[3] == 0x4F);
        void AddSharedUsageSource(int objectId, Func<PdfTrueTypeFontProgram?> source) {
            if (!sharedFontUsageSources.TryGetValue(objectId, out List<Func<PdfTrueTypeFontProgram?>>? sources))
                sharedFontUsageSources[objectId] = sources = new List<Func<PdfTrueTypeFontProgram?>>();
            sources.Add(source);
        }
        bool pdfA1Output = opts.PdfAIdentification?.Part == 1;
        var cidSetIds = new Dictionary<PdfTrueTypeFontProgram, int>();
        int EnsureCidSet(PdfTrueTypeFontProgram program) {
            if (!pdfA1Output) return 0;
            if (!cidSetIds.TryGetValue(program, out int id)) {
                id = AddCidSet(objects, program.GetUsedGlyphIds().Concat(program.GetAliasCharacterMappings().Select(static alias => alias.CharacterCode)));
                cidSetIds.Add(program, id);
            }
            return id;
        }

        void MergeSharedFontUsage(int objectId, PdfTrueTypeFontProgram target) {
            if (!sharedFontUsageSources.TryGetValue(objectId, out List<Func<PdfTrueTypeFontProgram?>>? sources)) return;
            foreach (Func<PdfTrueTypeFontProgram?> source in sources) {
                PdfTrueTypeFontProgram? program = source();
                if (program == null || ReferenceEquals(program, target)) continue;
                foreach ((int glyphId, string unicodeText) in program.GetUsedGlyphToUnicodeMappings()) target.RecordGlyphUsage(glyphId, unicodeText);
                target.MergeTextPinsFrom(program);
            }
        }
        var sharedNamedFontObjectIds = new Dictionary<(string FaceKey, byte[]? Data, string? FontName, int ShapingContextId), int>();
        bool requiresPdf16FileVersion = false;

        int GetShapingContextId(PdfCreateOptions fontOptions) {
            for (int index = 0; index < shapingContexts.Count; index++) {
                var context = shapingContexts[index];
                if (context.Mode == fontOptions.TextShapingModeSnapshot &&
                    ReferenceEquals(context.Provider, fontOptions.TextShapingProviderSnapshot) &&
                    string.Equals(context.Language, fontOptions.Language, StringComparison.Ordinal) &&
                    context.Features.Equals(fontOptions.DefaultTextFeatureSettings)) {
                    return index + 1;
                }
            }

            shapingContexts.Add((
                fontOptions.TextShapingModeSnapshot,
                fontOptions.TextShapingProviderSnapshot,
                fontOptions.Language,
                fontOptions.DefaultTextFeatureSettings));
            return shapingContexts.Count;
        }

        PdfPrintColorTransform? GetPrintColorTransform(PdfCreateOptions colorOptions) {
            if (!printColorTransforms.TryGetValue(colorOptions, out PdfPrintColorTransform? transform)) {
                transform = PdfPrintColorTransform.Create(colorOptions);
                printColorTransforms[colorOptions] = transform;
            }

            return transform;
        }

        int EnsureFont(PdfStandardFont font, PdfCreateOptions fontOptions) {
            fontOptions.TryGetEmbeddedStandardFont(font, out PdfEmbeddedFont? embeddedFont);
            var key = (
                font,
                embeddedFont?.DataSnapshot,
                embeddedFont?.FontName,
                IncludeToUnicode: embeddedFont == null && fontOptions.IncludeStandardFontToUnicodeMaps,
                ShapingContextId: embeddedFont == null ? 0 : GetShapingContextId(fontOptions));
            if (!fontObjectIds.TryGetValue(key, out int id)) {
                // Synthetic slant and weight are painted by the text matrix and render mode, so the styles a
                // single face backs share its embedded program.
                bool shareable = embeddedFont != null && IsTrueTypeData(embeddedFont.DataSnapshot);
                if (shareable && trueTypeFontObjectsByData.TryGetValue((embeddedFont!.DataSnapshot, key.ShapingContextId), out int ownerId) &&
                    pendingFontOptions.ContainsKey(ownerId)) {
                    id = ReserveObject(objects);
                    fontObjectIds[key] = id;
                    fontAliasOwners[id] = ownerId;
                    pendingFontAliases.Add((id, ownerId, font, fontOptions));
                    PdfStandardFont aliasFont = font;
                    PdfCreateOptions aliasOptions = fontOptions;
                    AddSharedUsageSource(ownerId, () => aliasOptions.TryGetEmbeddedStandardFontProgramForGeneration(aliasFont, out _, out PdfTrueTypeFontProgram? program) ? program : null);
                    return id;
                }
                if (shareable && trueTypeFontObjectsByData.TryGetValue((embeddedFont!.DataSnapshot, key.ShapingContextId), out id)) {
                    // A named face already owns this font object; record this slot's usage for its subset.
                    fontObjectIds[key] = id;
                    PdfStandardFont sharedFont = font;
                    PdfCreateOptions sharedOptions = fontOptions;
                    AddSharedUsageSource(id, () => sharedOptions.TryGetEmbeddedStandardFontProgramForGeneration(sharedFont, out _, out PdfTrueTypeFontProgram? program) ? program : null);
                    return id;
                }
                id = ReserveObject(objects);
                fontObjectIds[key] = id;
                pendingFontObjects.Add((id, font, fontOptions));
                pendingFontOptions[id] = new List<PdfCreateOptions> { fontOptions };
                if (shareable) trueTypeFontObjectsByData[(embeddedFont!.DataSnapshot, key.ShapingContextId)] = id;
            } else if (pendingFontOptions.TryGetValue(id, out List<PdfCreateOptions>? fontOptionsForId)) {
                if (!fontOptionsForId.Contains(fontOptions)) fontOptionsForId.Add(fontOptions);
            } else {
                PdfStandardFont sharedFont = font;
                PdfCreateOptions sharedOptions = fontOptions;
                AddSharedUsageSource(fontAliasOwners.TryGetValue(id, out int usageOwner) ? usageOwner : id, () => sharedOptions.TryGetEmbeddedStandardFontProgramForGeneration(sharedFont, out _, out PdfTrueTypeFontProgram? program) ? program : null);
            }
            return id;
        }

        int EnsureNamedFont(PdfNamedFontFace font, PdfCreateOptions fontOptions) {
            if (!namedFontObjectIds.TryGetValue(fontOptions, out Dictionary<PdfNamedFontFace, int>? optionFontObjectIds)) {
                optionFontObjectIds = new Dictionary<PdfNamedFontFace, int>();
                namedFontObjectIds[fontOptions] = optionFontObjectIds;
            }

            if (!optionFontObjectIds.TryGetValue(font, out int id)) {
                // Sections that resolve the same face to the same font bytes share one subset.
                fontOptions.TryGetNamedFontData(font, out byte[]? namedData, out string? namedFontName);
                int shapingContextId = GetShapingContextId(fontOptions);
                var sharedKey = (font.FaceKey, namedData, namedFontName, shapingContextId);
                if (namedData != null && sharedNamedFontObjectIds.TryGetValue(sharedKey, out id)) {
                    pendingNamedFontOptions[id].Add(fontOptions);
                } else if (IsTrueTypeData(namedData) && trueTypeFontObjectsByData.TryGetValue((namedData!, shapingContextId), out id)) {
                    // A standard slot or another named family already owns these font bytes.
                    PdfNamedFontFace sharedFace = font;
                    PdfCreateOptions sharedOptions = fontOptions;
                    AddSharedUsageSource(id, () => sharedOptions.TryGetNamedFontProgramForGeneration(sharedFace, out PdfTrueTypeFontProgram? program) ? program : null);
                } else {
                    id = ReserveObject(objects);
                    pendingNamedFontObjects.Add((id, font, fontOptions));
                    pendingNamedFontOptions[id] = new List<PdfCreateOptions> { fontOptions };
                    if (namedData != null) sharedNamedFontObjectIds[sharedKey] = id;
                    if (IsTrueTypeData(namedData)) trueTypeFontObjectsByData[(namedData!, shapingContextId)] = id;
                }
                optionFontObjectIds[font] = id;
            }

            return id;
        }

        var pendingSearchableFonts = new List<(int SourceId, int Id, SearchableFontBank Bank)>();

        void MaterializePendingFontObjects() {
            foreach (var pendingFont in pendingFontObjects) {
                if (pendingFont.Options.TryGetEmbeddedStandardFontProgramForGeneration(pendingFont.Font, out PdfEmbeddedFont? _, out PdfTrueTypeFontProgram? fontProgram) &&
                    fontProgram != null) {
                    foreach (PdfCreateOptions otherOptions in pendingFontOptions[pendingFont.ObjectId]) {
                        if (ReferenceEquals(otherOptions, pendingFont.Options) ||
                            !otherOptions.TryGetEmbeddedStandardFontProgramForGeneration(pendingFont.Font, out _, out PdfTrueTypeFontProgram? otherProgram) ||
                            otherProgram == null ||
                            ReferenceEquals(otherProgram, fontProgram)) {
                            continue;
                        }

                        foreach ((int glyphId, string unicodeText) in otherProgram.GetUsedGlyphToUnicodeMappings()) {
                            fontProgram.RecordGlyphUsage(glyphId, unicodeText);
                        }
                        fontProgram.MergeTextPinsFrom(otherProgram);
                    }

                    MergeSharedFontUsage(pendingFont.ObjectId, fontProgram);
                    int fontFileId = AddTrueTypeFontFileObject(objects, fontProgram, opts.CompressEmbeddedFonts,
                        pendingFont.Options, "embedded-font:" + pendingFont.Font, cancellationToken);
                    int descriptorId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildTrueTypeFontDescriptorObject(fontProgram, fontFileId, cidSetObjectId: EnsureCidSet(fontProgram)));
                    byte[]? cidToGlyphMap = fontProgram.BuildCidToGlyphMap();
                    int cidToGlyphMapId = cidToGlyphMap == null ? 0 : opts.CompressEmbeddedFonts
                        ? AddFlateStreamObject(objects, cidToGlyphMap)
                        : AddStreamObject(objects, cidToGlyphMap);
                    int descendantFontId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildCidFontType2DescendantObject(fontProgram, descriptorId, cidToGlyphMapId));
                    int toUnicodeObjectId = AddToUnicodeStreamObject(objects, PdfToUnicodeCMapBuilder.BuildToUnicodeCMap(fontProgram), opts);
                    ReplaceObject(objects, pendingFont.ObjectId, PdfStandardFontDictionaryBuilder.BuildEmbeddedType0FontObject(fontProgram, descendantFontId, toUnicodeObjectId));
                    MaterializeSearchableFonts(objects, pendingSearchableFonts, pendingFont.ObjectId, fontProgram.SubsetFontName, descriptorId, trueType: true);
                    materializedTrueTypeFonts[pendingFont.ObjectId] = (fontProgram, fontFileId, cidToGlyphMapId, toUnicodeObjectId);
                } else if (pendingFont.Options.TryGetEmbeddedStandardOpenTypeCffFontProgramForGeneration(pendingFont.Font, out PdfEmbeddedFont? _, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
                    cffFontProgram != null) {
                    foreach (PdfCreateOptions otherOptions in pendingFontOptions[pendingFont.ObjectId]) {
                        if (ReferenceEquals(otherOptions, pendingFont.Options) ||
                            !otherOptions.TryGetEmbeddedStandardOpenTypeCffFontProgramForGeneration(pendingFont.Font, out _, out PdfOpenTypeCffFontProgram? otherProgram) ||
                            otherProgram == null ||
                            ReferenceEquals(otherProgram, cffFontProgram)) {
                            continue;
                        }

                        foreach ((int glyphId, string unicodeText) in otherProgram.GetUsedGlyphToUnicodeMappings()) {
                            cffFontProgram.RecordGlyphUsage(glyphId, unicodeText);
                        }
                        cffFontProgram.MergeTextPinsFrom(otherProgram);
                    }

                    PdfOpenTypeCffCompactFontFile compactFontFile = cffFontProgram.BuildCompactOpenTypeFontFilePlan(allowCidKeyedCff: true, requireBareCff: opts.WritesOpaqueArtwork);
                    // PDF 1.4 already has the bare CFF program; only the OpenType wrapper needs PDF 1.6.
                    requiresPdf16FileVersion |= !opts.WritesOpaqueArtwork || compactFontFile.FontFileSubtype == PdfOpenTypeCffCompactFontFile.OpenTypeSubtype;
                    pendingFont.Options.AddFontDiagnostics(
                        pendingFont.Font,
                        PdfFontDiagnostics.AnalyzeOpenTypeCffCompactEmbedding(cffFontProgram, "embedded-font:" + pendingFont.Font, compactFontFile));
                    string cffSubsetName = compactFontFile.CharStringSubset?.IsSubset == true
                        ? PdfSubsetTag.Apply(cffFontProgram.FontName, cffFontProgram.GetUsedGlyphIds(), compactFontFile.Data) : cffFontProgram.FontName;
                    int fontFileId = AddOpenTypeCffFontFileObject(objects, cffFontProgram, compactFontFile,
                        opts.CompressEmbeddedFonts, pendingFont.Options, "embedded-font:" + pendingFont.Font, cancellationToken);
                    int descriptorId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildOpenTypeCffFontDescriptorObject(cffFontProgram, fontFileId, cffSubsetName, pdfA1Output ? AddCidSet(objects, cffFontProgram.GetUsedGlyphIds()) : 0));
                    int descendantFontId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildCidFontType0DescendantObject(cffFontProgram, descriptorId, cffSubsetName));
                    int toUnicodeObjectId = AddToUnicodeStreamObject(objects, PdfToUnicodeCMapBuilder.BuildToUnicodeCMap(cffFontProgram), opts);
                    ReplaceObject(objects, pendingFont.ObjectId, PdfStandardFontDictionaryBuilder.BuildEmbeddedType0FontObject(cffFontProgram, descendantFontId, toUnicodeObjectId, cffSubsetName));
                    MaterializeSearchableFonts(objects, pendingSearchableFonts, pendingFont.ObjectId, cffSubsetName, descriptorId: descriptorId, descendantId: descendantFontId);
                } else {
                    int toUnicodeObjectId = opts.IncludeStandardFontToUnicodeMaps
                        ? AddToUnicodeStreamObject(objects, PdfToUnicodeCMapBuilder.BuildWinAnsiToUnicodeCMap(), opts)
                        : 0;
                    ReplaceObject(objects, pendingFont.ObjectId, PdfStandardFontDictionaryBuilder.BuildStandardType1FontObject(pendingFont.Font, toUnicodeObjectId));
                    MaterializeSearchableFonts(objects, pendingSearchableFonts, pendingFont.ObjectId, pendingFont.Font.ToBaseFontName());
                }
            }

            foreach (var alias in pendingFontAliases) {
                if (materializedTrueTypeFonts.TryGetValue(alias.OwnerId, out var owner) &&
                    alias.Options.TryGetEmbeddedStandardFontProgramForGeneration(alias.Font, out PdfEmbeddedFont? _, out PdfTrueTypeFontProgram? aliasProgram) &&
                    aliasProgram != null) {
                    // The alias keeps its own style name under the owner's subset tag.
                    string ownerName = owner.Program.SubsetFontName;
                    string tag = ownerName.EndsWith(owner.Program.FontName, StringComparison.Ordinal)
                        ? ownerName.Substring(0, ownerName.Length - owner.Program.FontName.Length) : string.Empty;
                    string aliasName = tag + aliasProgram.FontName;
                    int descriptorId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildTrueTypeFontDescriptorObject(owner.Program, owner.FontFileId, aliasName, EnsureCidSet(owner.Program)));
                    int descendantFontId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildCidFontType2DescendantObject(owner.Program, descriptorId, owner.CidToGlyphMapId, aliasName));
                    ReplaceObject(objects, alias.ObjectId, PdfStandardFontDictionaryBuilder.BuildEmbeddedType0FontObject(owner.Program, descendantFontId, owner.ToUnicodeId, aliasName));
                    MaterializeSearchableFonts(objects, pendingSearchableFonts, alias.ObjectId, aliasName, descriptorId, trueType: true);
                } else {
                    // The owner could not embed these bytes, so neither can the alias.
                    ReplaceObject(objects, alias.ObjectId, PdfStandardFontDictionaryBuilder.BuildStandardType1FontObject(alias.Font, 0));
                    MaterializeSearchableFonts(objects, pendingSearchableFonts, alias.ObjectId, alias.Font.ToBaseFontName());
                }
            }

            foreach (var pendingFont in pendingNamedFontObjects) {
                if (pendingFont.Options.TryGetNamedFontProgramForGeneration(pendingFont.Font, out PdfTrueTypeFontProgram? fontProgram) &&
                    fontProgram != null) {
                    foreach (PdfCreateOptions otherOptions in pendingNamedFontOptions[pendingFont.ObjectId]) {
                        if (ReferenceEquals(otherOptions, pendingFont.Options) ||
                            !otherOptions.TryGetNamedFontProgramForGeneration(pendingFont.Font, out PdfTrueTypeFontProgram? otherProgram) ||
                            otherProgram == null || ReferenceEquals(otherProgram, fontProgram)) continue;
                        foreach ((int glyphId, string unicodeText) in otherProgram.GetUsedGlyphToUnicodeMappings())
                            fontProgram.RecordGlyphUsage(glyphId, unicodeText);
                        fontProgram.MergeTextPinsFrom(otherProgram);
                    }
                    MergeSharedFontUsage(pendingFont.ObjectId, fontProgram);
                    int fontFileId = AddTrueTypeFontFileObject(objects, fontProgram, opts.CompressEmbeddedFonts,
                        pendingFont.Options, "named-font:" + pendingFont.Font.FaceKey, cancellationToken);
                    int descriptorId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildTrueTypeFontDescriptorObject(fontProgram, fontFileId, cidSetObjectId: EnsureCidSet(fontProgram)));
                    byte[]? cidToGlyphMap = fontProgram.BuildCidToGlyphMap();
                    int cidToGlyphMapId = cidToGlyphMap == null ? 0 : opts.CompressEmbeddedFonts
                        ? AddFlateStreamObject(objects, cidToGlyphMap)
                        : AddStreamObject(objects, cidToGlyphMap);
                    int descendantFontId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildCidFontType2DescendantObject(fontProgram, descriptorId, cidToGlyphMapId));
                    int toUnicodeObjectId = AddToUnicodeStreamObject(objects, PdfToUnicodeCMapBuilder.BuildToUnicodeCMap(fontProgram), opts);
                    ReplaceObject(objects, pendingFont.ObjectId, PdfStandardFontDictionaryBuilder.BuildEmbeddedType0FontObject(fontProgram, descendantFontId, toUnicodeObjectId));
                } else if (pendingFont.Options.TryGetNamedOpenTypeCffFontProgramForGeneration(pendingFont.Font, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
                           cffFontProgram != null) {
                    foreach (PdfCreateOptions otherOptions in pendingNamedFontOptions[pendingFont.ObjectId]) {
                        if (ReferenceEquals(otherOptions, pendingFont.Options) ||
                            !otherOptions.TryGetNamedOpenTypeCffFontProgramForGeneration(pendingFont.Font, out PdfOpenTypeCffFontProgram? otherProgram) ||
                            otherProgram == null || ReferenceEquals(otherProgram, cffFontProgram)) continue;
                        foreach ((int glyphId, string unicodeText) in otherProgram.GetUsedGlyphToUnicodeMappings())
                            cffFontProgram.RecordGlyphUsage(glyphId, unicodeText);
                        cffFontProgram.MergeTextPinsFrom(otherProgram);
                    }
                    PdfOpenTypeCffCompactFontFile compactFontFile = cffFontProgram.BuildCompactOpenTypeFontFilePlan(allowCidKeyedCff: true, requireBareCff: opts.WritesOpaqueArtwork);
                    requiresPdf16FileVersion |= !opts.WritesOpaqueArtwork || compactFontFile.FontFileSubtype == PdfOpenTypeCffCompactFontFile.OpenTypeSubtype;
                    pendingFont.Options.AddFontDiagnostics(
                        PdfStandardFont.Helvetica,
                        PdfFontDiagnostics.AnalyzeOpenTypeCffCompactEmbedding(cffFontProgram, "named-font:" + pendingFont.Font.FaceKey, compactFontFile));
                    string cffSubsetName = compactFontFile.CharStringSubset?.IsSubset == true
                        ? PdfSubsetTag.Apply(cffFontProgram.FontName, cffFontProgram.GetUsedGlyphIds(), compactFontFile.Data) : cffFontProgram.FontName;
                    int fontFileId = AddOpenTypeCffFontFileObject(objects, cffFontProgram, compactFontFile,
                        opts.CompressEmbeddedFonts, pendingFont.Options, "named-font:" + pendingFont.Font.FaceKey, cancellationToken);
                    int descriptorId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildOpenTypeCffFontDescriptorObject(cffFontProgram, fontFileId, cffSubsetName, pdfA1Output ? AddCidSet(objects, cffFontProgram.GetUsedGlyphIds()) : 0));
                    int descendantFontId = AddObject(objects, PdfStandardFontDictionaryBuilder.BuildCidFontType0DescendantObject(cffFontProgram, descriptorId, cffSubsetName));
                    int toUnicodeObjectId = AddToUnicodeStreamObject(objects, PdfToUnicodeCMapBuilder.BuildToUnicodeCMap(cffFontProgram), opts);
                    ReplaceObject(objects, pendingFont.ObjectId, PdfStandardFontDictionaryBuilder.BuildEmbeddedType0FontObject(cffFontProgram, descendantFontId, toUnicodeObjectId, cffSubsetName));
                } else {
                    throw new InvalidOperationException("Named font resource '" + pendingFont.Font.FamilyName + "' could not be materialized.");
                }
            }
        }

        int EnsureFormHelveticaFont(PdfCreateOptions formOptions) {
            if (!formHelveticaFontIds.TryGetValue(formOptions, out int formHelveticaFontId)) {
                formHelveticaFontId = ShouldUseEmbeddedFormHelveticaFont(formOptions)
                    ? EnsureFont(PdfStandardFont.Helvetica, formOptions)
                    : AddObject(objects, PdfStandardFontDictionaryBuilder.BuildStandardType1FontObject(PdfStandardFont.Helvetica));
                formHelveticaFontIds[formOptions] = formHelveticaFontId;
            }

            return formHelveticaFontId;
        }

        bool ShouldUseEmbeddedFormHelveticaFont(PdfCreateOptions formOptions) =>
            (formOptions.TryGetEmbeddedStandardFontProgram(PdfStandardFont.Helvetica, out PdfTrueTypeFontProgram? fontProgram) &&
            fontProgram != null) ||
            (formOptions.TryGetEmbeddedStandardOpenTypeCffFontProgram(PdfStandardFont.Helvetica, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
            cffFontProgram != null);

        // Create content streams and page objects
        int totalPages = pageCount;
        var pageNumberInfos = BuildPageNumberInfos(layout.Pages);
        int nextStructParentIndex = 0;
        // Compare small image sets directly, then index larger sets so related images with equal base
        // streams and different masks do not require a full comparison against every earlier image.
        const int DirectImageComparisonLimit = 8;
        var imageXObjectIds = new List<(PdfImageStream Stream, int Id)>();
        Dictionary<string, List<(PdfImageStream Stream, int Id)>>? imageXObjectIdsByHash = null;
        var bilevelCache = new Dictionary<string, (byte[] Data, string Suffix)?>(StringComparer.Ordinal);
        var optimizedImageCache = new Dictionary<string, OfficeImageOptimizationResult>(StringComparer.Ordinal);
        // Each SVG Form is written once per print-color context and referenced from every page that draws it.
        var svgFormIds = new Dictionary<(SvgFormXObject Form, PdfPrintColorTransform? Colors), int>();
        LayoutContext? svgBinder = null;

        int EnsureSvgFormResource(SvgFormXObject form, PdfCreateOptions formOptions, List<(string Name, int Id)> pageXObjects) {
            // Converted colors live inside the Form, so a page with another conversion needs its own copy.
            PdfPrintColorTransform? formColorTransform = formOptions.ConvertVectorColorsToPdfXPrintCondition
                ? GetPrintColorTransform(formOptions)
                : null;
            if (!svgFormIds.TryGetValue((form, formColorTransform), out int formId)) {
                formId = AddSvgFormXObject(objects, form, formColorTransform, formOptions.WritesOpaqueArtwork, cancellationToken);
                svgFormIds.Add((form, formColorTransform), formId);
            }
            bool listed = false;
            foreach ((string Name, int Id) entry in pageXObjects) {
                if (entry.Id == formId && string.Equals(entry.Name, form.ResourceName, StringComparison.Ordinal)) { listed = true; break; }
            }
            if (!listed) pageXObjects.Add((form.ResourceName, formId));
            return formId;
        }

        byte[]? srgbImageProfile = null;
        int srgbImageProfileId = 0;

        int EnsureImageXObject(PdfImageStream imageStream) {
            imageStream = PrepareImageStreamForVersion(imageStream, serializationFileVersion, cancellationToken);
            if (imageXObjectIdsByHash == null) {
                foreach ((PdfImageStream written, int existingImageId) in imageXObjectIds) {
                    if (SameImageStream(written, imageStream)) return existingImageId;
                }

                if (imageXObjectIds.Count >= DirectImageComparisonLimit) {
                    imageXObjectIdsByHash = new Dictionary<string, List<(PdfImageStream Stream, int Id)>>(StringComparer.Ordinal);
                    foreach ((PdfImageStream written, int existingImageId) in imageXObjectIds) {
                        AddImageXObjectToHashIndex(imageXObjectIdsByHash, BuildImageXObjectCacheKey(written), written, existingImageId);
                    }
                }
            }

            string? cacheKey = null;
            if (imageXObjectIdsByHash != null) {
                // Prepared streams are cloned as descriptors but retain their payload arrays. Keep common
                // repeated placements of the first images on the reference-fast path.
                for (int index = 0; index < DirectImageComparisonLimit; index++) {
                    PdfImageStream written = imageXObjectIds[index].Stream;
                    if (ReferenceEquals(written.Data, imageStream.Data) && SameImageStream(written, imageStream)) {
                        return imageXObjectIds[index].Id;
                    }
                }

                cacheKey = BuildImageXObjectCacheKey(imageStream);
                if (imageXObjectIdsByHash.TryGetValue(cacheKey, out List<(PdfImageStream Stream, int Id)>? matches)) {
                    foreach ((PdfImageStream written, int existingImageId) in matches) {
                        if (SameImageStream(written, imageStream)) return existingImageId;
                    }
                }
            }

            int? softMaskId = null;
            if (imageStream.SoftMask != null) {
                string softMaskDictionary = PdfImageXObjectDictionaryBuilder.BuildStreamDictionary(imageStream.SoftMask);
                softMaskId = AddStreamObject(objects, softMaskDictionary, imageStream.SoftMask.Data);
            }

            int? iccProfileId = null;
            if (imageStream.IccProfile != null) {
                bool sharedProfile = ReferenceEquals(imageStream.IccProfile, srgbImageProfile);
                iccProfileId = sharedProfile && srgbImageProfileId > 0 ? srgbImageProfileId
                    : AddStreamObject(objects, BuildImageIccDictionary(imageStream), imageStream.IccProfile);
                if (sharedProfile) srgbImageProfileId = iccProfileId.Value;
            }
            string imageDictionary = PdfImageXObjectDictionaryBuilder.BuildStreamDictionary(imageStream, softMaskId, iccProfileId);
            int imageId = AddStreamObject(objects, imageDictionary, imageStream.Data);
            imageXObjectIds.Add((imageStream, imageId));
            if (imageXObjectIdsByHash != null) {
                AddImageXObjectToHashIndex(imageXObjectIdsByHash, cacheKey ?? BuildImageXObjectCacheKey(imageStream), imageStream, imageId);
            }
            return imageId;
        }

        var layerDefinitions = layout.Pages
            .SelectMany(page => page.Layers)
            .Distinct()
            .OrderBy(definition => definition.Id)
            .ToList();
        var optionalContentGroupIds = new Dictionary<PdfLayerDefinition, int>();
        var positionedRadioPlans = new Dictionary<string, PositionedRadioButtonSerializationPlan>(StringComparer.Ordinal);
        var inlineFormPlans = new Dictionary<PdfInlineFormField, InlineFormSerializationPlan>(new InlineFormIdentityComparer());
        HashSet<PdfInlineFormField> repeatedCheckBoxes = FindRepeatedInlineCheckBoxes(layout.Pages.SelectMany(page => page.FormFields));
        foreach (PdfLayerDefinition definition in layerDefinitions) {
            optionalContentGroupIds[definition] = AddObject(objects, PdfOptionalContentDictionaryBuilder.BuildGroup(definition));
        }
        int optionalContentPropertiesId = layerDefinitions.Count == 0
            ? 0
            : AddObject(objects, PdfOptionalContentDictionaryBuilder.BuildProperties(layerDefinitions, optionalContentGroupIds));

        var runningShapePaintCache = new RunningShapePaintCache();
        for (int pageIndex = 0; pageIndex < layout.Pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            var page = layout.Pages[pageIndex];
            // Make a resources dict that references the fonts we declared
            var pageOpts = page.Options ?? opts;
            var pageNumberInfo = pageNumberInfos[pageIndex];
            int headerFooterVariantPageNumber = pageOpts.GetHeaderFooterVariantPageNumber(pageNumberInfo.VariantPageNumber, pageNumberInfo.PageNumber);
            int headerFooterPageNumber = pageNumberInfo.PageNumber;
            int headerFooterTotalPages = pageNumberInfo.TotalPages;
            using PdfPageContentBytes pageContentBytes = layout.ReadContentBytes(page.Content);
            HashSet<string> pageResourceNames = CollectPdfResourceNames(pageContentBytes.Buffer, pageContentBytes.Length);
            foreach (PageImage svgImage in page.Images) {
                // Inline SVG paint is page content too; its fonts must be declared with the page's.
                if (svgImage.SvgContent != null) pageResourceNames.UnionWith(CollectPdfResourceNames(svgImage.SvgContent));
            }
            var pageFontResources = new Dictionary<PdfStandardFont, string>();
            var pageNamedFontResources = new Dictionary<PdfNamedFontFace, string>();
            string EnsurePageFontResource(PdfStandardFont font, string preferredAlias) {
                if (pageFontResources.TryGetValue(font, out string? existingAlias)) {
                    return existingAlias;
                }

                string alias = preferredAlias;
                int aliasIndex = pageFontResources.Count + 1;
                while (pageFontResources.Values.Contains(alias, StringComparer.Ordinal)) {
                    alias = "F" + aliasIndex.ToString(CultureInfo.InvariantCulture);
                    aliasIndex++;
                }

                pageFontResources[font] = alias;
                EnsureFont(font, pageOpts);
                return alias;
            }
            bool LayoutUsesFontResource(string resourceName) {
                if (pageResourceNames.Contains(resourceName)) {
                    return true;
                }

                string qualifiedName = "/" + resourceName;
                foreach (PageEffectGroup effect in page.EffectGroups) {
                    using PdfPageContentBytes effectBytes = layout.ReadContentBytes(effect.Content);
                    if (UsesPdfResource(effectBytes.Buffer, effectBytes.Length, qualifiedName)) {
                        return true;
                    }
                }

                return false;
            }

            var normalFont = ChooseNormal(pageOpts.DefaultFont);
            // Reserve only aliases used by page/effect content or an explicit
            // resource dependency; another standard face does not require F1.
            if (LayoutUsesFontResource("F1")) {
                EnsurePageFontResource(normalFont, "F1");
            }
            if (LayoutUsesFontResource("F2")) {
                EnsurePageFontResource(ChooseBold(normalFont), "F2");
            }
            if (LayoutUsesFontResource("F3")) {
                EnsurePageFontResource(ChooseItalic(normalFont), "F3");
            }
            if (LayoutUsesFontResource("F4")) {
                EnsurePageFontResource(ChooseBoldItalic(normalFont), "F4");
            }
            foreach (PdfStandardFont usedFont in page.UsedFonts) {
                EnsurePageFontResource(usedFont, GetStandardFontResourceName(usedFont, normalFont));
            }
            foreach (PdfNamedFontFace usedFont in page.UsedNamedFonts.OrderBy(font => font.ResourceName, StringComparer.Ordinal)) {
                pageNamedFontResources[usedFont] = usedFont.ResourceName;
                EnsureNamedFont(usedFont, pageOpts);
            }
            PdfTextWatermark? textWatermark = pageOpts.GetTextWatermarkForPage(pageNumberInfo.VariantPageNumber, pageNumberInfo.PageNumber);
            string? watermarkFontAlias = null;
            string? textWatermarkGraphicsStateName = null;
            if (textWatermark != null && textWatermark.Opacity > 0D) {
                watermarkFontAlias = EnsurePageFontResource(GetTextWatermarkFont(textWatermark), "FW");
                EnsurePageTextRunFontResources(BuildTextWatermarkRuns(textWatermark, pageOpts), ChooseNormal(textWatermark.Font), pageOpts,
                    EnsurePageFontResource, EnsureRunningTextNamedFontResource);
                if (textWatermark.Opacity < 1D) {
                    textWatermarkGraphicsStateName = EnsureHeaderFooterGraphicsState(page, textWatermark.Opacity, textWatermark.Opacity);
                }
            }
            PdfPageBackgroundImage? pageBackgroundImage = pageOpts.PageBackgroundImageSnapshot;
            if (pageBackgroundImage != null && pageBackgroundImage.Opacity > 0D) {
                AddPageBackgroundImage(page, pageOpts, pageBackgroundImage);
            }
            PdfImageWatermark? imageWatermark = pageOpts.GetImageWatermarkForPage(pageNumberInfo.VariantPageNumber, pageNumberInfo.PageNumber);
            if (imageWatermark != null && imageWatermark.Opacity > 0D) {
                AddImageWatermark(page, pageOpts, imageWatermark);
            }
            PdfPageBorder? pageBorder = pageOpts.PageBorderSnapshot;
            if (pageBorder?.Frame?.AppliesTo(pageNumberInfo.VariantPageNumber) == false) pageBorder = null;
            string? pageBorderGraphicsStateName = null;
            if (pageBorder != null && pageBorder.Opacity > 0D && pageBorder.Opacity < 1D) {
                pageBorderGraphicsStateName = EnsureHeaderFooterGraphicsState(page, 1D, pageBorder.Opacity);
            }
            string pageBackgroundShapeContent = BuildPageBackgroundShapes(page, pageOpts.PageBackgroundShapeSnapshots, pageIndex == 0);
            void EnsurePageNamedFontResource(PdfNamedFontFace font) {
                pageNamedFontResources[font] = font.ResourceName;
                EnsureNamedFont(font, pageOpts);
            }
            // Styled header and footer runs can use faces other than the running text font. Their glyphs are
            // recorded while the text is built, so the final glyph mapping check has to include those faces.
            string EnsureRunningTextFontResource(PdfStandardFont font, string preferredAlias) {
                AddGeneratedFontUsage(runningTextFontUsages, font, pageOpts);
                return EnsurePageFontResource(font, preferredAlias);
            }
            void EnsureRunningTextNamedFontResource(PdfNamedFontFace font) {
                AddGeneratedFontUsage(runningTextFontUsages, font, pageOpts);
                EnsurePageNamedFontResource(font);
            }

            string? headerFontAlias = null;
            if (pageOpts.HasHeaderTextContentForPage(headerFooterVariantPageNumber)) {
                if (TryResolvePageTextNamedFont(pageOpts, pageOpts.HeaderFontFamily, pageOpts.HeaderFont, out PdfNamedFontFace headerNamedFont)) {
                    EnsurePageNamedFontResource(headerNamedFont);
                    headerFontAlias = headerNamedFont.ResourceName;
                } else {
                    headerFontAlias = EnsurePageFontResource(pageOpts.HeaderFont, "F5");
                }
                EnsurePageTextFontResources(pageOpts, headerFooterVariantPageNumber, headerFooterPageNumber, headerFooterTotalPages, totalPages, pageOpts.HeaderFont, pageOpts.HeaderFontSize.ToPoints(), isHeader: true, EnsureRunningTextFontResource, EnsureRunningTextNamedFontResource);
            }
            string? footerFontAlias = null;
            if (pageOpts.HasFooterTextContentForPage(headerFooterVariantPageNumber)) {
                if (TryResolvePageTextNamedFont(pageOpts, pageOpts.FooterFontFamily, pageOpts.FooterFont, out PdfNamedFontFace footerNamedFont)) {
                    EnsurePageNamedFontResource(footerNamedFont);
                    footerFontAlias = footerNamedFont.ResourceName;
                } else {
                    footerFontAlias = EnsurePageFontResource(pageOpts.FooterFont, "F6");
                }
                EnsurePageTextFontResources(pageOpts, headerFooterVariantPageNumber, headerFooterPageNumber, headerFooterTotalPages, totalPages, pageOpts.FooterFont, pageOpts.FooterFontSize.ToPoints(), isHeader: false, EnsureRunningTextFontResource, EnsureRunningTextNamedFontResource);
            }

            string headerFooterShapeContent = BuildHeaderFooterShapes(
                runningShapePaintCache,
                page,
                pageOpts,
                headerFooterVariantPageNumber,
                headerFooterPageNumber,
                headerFooterTotalPages,
                totalPages);

            // Header, footer and watermark text is page content. Build it before this page's images and
            // opacity states get their objects, so its color glyphs take resources from this page.
            string? headerText = null, footerText = null, watermarkText = null;
            bool watermarkGroup = UsesTextWatermarkGroup(pageOpts, textWatermark, watermarkFontAlias);
            IColorGlyphPage? previousColorGlyphPage = ContentStreamBuilder.ExchangeColorGlyphPage(new PageColorGlyphs(page, pageOpts));
            try {
                if (pageOpts.HasHeaderTextContentForPage(headerFooterVariantPageNumber))
                    headerText = BuildHeader(pageOpts, headerFooterVariantPageNumber, headerFooterPageNumber, headerFooterTotalPages, totalPages, pageOpts.HeaderFont, headerFontAlias!, pageFontResources, pageNamedFontResources);
                if (pageOpts.HasFooterTextContentForPage(headerFooterVariantPageNumber))
                    footerText = BuildFooter(pageOpts, headerFooterVariantPageNumber, headerFooterPageNumber, headerFooterTotalPages, totalPages, pageOpts.FooterFont, footerFontAlias!, pageFontResources, pageNamedFontResources);
                if (textWatermark != null && textWatermark.Opacity > 0D && !string.IsNullOrEmpty(watermarkFontAlias)) {
                    // A group composes its own opacity; otherwise the watermark's opacity state also scales translucent layers.
                    string? graphicsStateName = watermarkGroup ? null : textWatermarkGraphicsStateName;
                    var content = new StringBuilder();
                    using (ContentStreamBuilder.ScaleColorGlyphAlpha(graphicsStateName == null ? 1D : textWatermark.Opacity)) {
                        AppendTextWatermark(content, pageOpts, textWatermark, watermarkFontAlias!, pageFontResources, pageNamedFontResources, graphicsStateName);
                    }
                    watermarkText = content.ToString();
                }
            } finally {
                ContentStreamBuilder.ExchangeColorGlyphPage(previousColorGlyphPage);
            }

            var fontResources = new List<(string Name, int Id)>();
            foreach (var kvp in pageFontResources.OrderBy(kvp => kvp.Value, StringComparer.Ordinal)) {
                fontResources.Add((kvp.Value, EnsureFont(kvp.Key, pageOpts)));
            }
            foreach (var kvp in pageNamedFontResources.OrderBy(kvp => kvp.Value, StringComparer.Ordinal)) {
                fontResources.Add((kvp.Value, EnsureNamedFont(kvp.Key, pageOpts)));
            }

            foreach (var bank in page.SearchableFonts.Banks) {
                int id = ReserveObject(objects);
                pendingSearchableFonts.Add((EnsureFont(normalFont, pageOpts), id, bank));
                fontResources.Add((bank.Name, id));
            }

            var graphicsStates = new List<(string Name, int Id)>();
            if (page.GraphicsStates.Count > 0) {
                foreach (var state in page.GraphicsStates) {
                    int gsId = AddObject(objects, PdfVisualResourceDictionaryBuilder.BuildExtGStateObject(state.FillOpacity, state.StrokeOpacity, state.BlendMode));
                    graphicsStates.Add(("/" + state.Name, gsId));
                }
            }

            var xobjects = new List<(string Name, int Id)>();
            var shadings = new List<(string Name, int Id)>();
            if (page.Shadings.Count > 0) {
                PdfPrintColorTransform? shadingColorTransform = pageOpts.ConvertVectorColorsToPdfXPrintCondition
                    ? GetPrintColorTransform(pageOpts)
                    : null;
                AddShadingResources(objects, page.Shadings, shadingColorTransform, graphicsStates, xobjects, shadings, pageOpts.WritesOpaqueArtwork, cancellationToken);
            }

            // Content stream (append image draw commands at end)
            AddHeaderFooterImages(
                page,
                pageOpts,
                headerFooterVariantPageNumber,
                headerFooterPageNumber,
                headerFooterTotalPages,
                totalPages);
            if (markInfo) {
                AssignFigureMarkedContentIds(page);
            }

            if (page.Images.Count > 0) {
                var pageImageResourceNames = new Dictionary<int, string>();
                for (int i = 0; i < page.Images.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    var img = page.Images[i];
                    if (img.SvgForm != null) {
                        img.ObjectId = EnsureSvgFormResource(img.SvgForm, pageOpts, xobjects);
                        img.Name = img.SvgForm.ResourceName;
                        continue;
                    }
                    if (img.SvgContent != null) continue;
                    if (img.Info.Format == OfficeImageFormat.Svg) {
                        svgBinder ??= new LayoutContext(opts, sharedPageContents: layout.ContentStore, isRunningContent: true,
                            svgForms: layout.SvgForms, cancellationToken: cancellationToken);
                        svgBinder.BindWrittenSvgImage(page, pageOpts, img);
                        if (img.SvgForm != null) {
                            img.ObjectId = EnsureSvgFormResource(img.SvgForm, pageOpts, xobjects);
                            img.Name = img.SvgForm.ResourceName;
                            continue;
                        }
                    }
                    string? colorNote = img.PreparedStream?.ColorNote;
                    if (img.PreparedStream?.OmittedContent is string omittedContent)
                        opts.AddLayoutDiagnostic(OfficeDiagnosticCodes.ImageSourceSvgPreviewLoss, "Image", OfficeMetafileSvgConverter.DescribeOmission(omittedContent),
                            PdfLayoutDiagnosticKind.SimplifiedContent, lossKind: OfficeConversionLossKind.Omission);
                    int sourceBits = img.PreparedStream == null ? 0 : img.PreparedStream.DeepSourceBits > 0 ? img.PreparedStream.DeepSourceBits : img.PreparedStream.BitsPerComponent;
                    if (!img.IsOpacityData) ApplyPlacementAwareImageOptimization(img, opts, optimizedImageCache, cancellationToken);
                    if (!TryBuildImageStream(img, out var imageStream, out string? unsupportedReason)) {
                        throw new NotSupportedException(unsupportedReason ?? "Image format is not supported.");
                    }

                    PdfPrintColorTransform? imageColorTransform = pageOpts.ConvertRasterImagesToPdfXPrintCondition && !img.IsOpacityData
                        ? GetPrintColorTransform(pageOpts)
                        : null;
                    // Opaque output cannot keep alpha, and PDF 1.4 readers know ICC profiles only up to version 2.
                    bool repaintImage = imageColorTransform != null || !img.IsOpacityData && pageOpts.WritesOpaqueArtwork &&
                        (imageStream.SoftMask != null || img.FlattenedOpacity < 1D || !IsVersion2IccProfile(imageStream.IccProfile) ||
                            pdfA1Output && imageStream.DictionarySuffix.Contains("/DeviceCMYK"));
                    if (repaintImage) {
                        if (!TryRepaintImageStream(
                                img.Data,
                                imageStream,
                                imageColorTransform,
                                pageOpts.WritesOpaqueArtwork,
                                img.FlattenedOpacity,
                                pageOpts.PdfXTransparencyBackground,
                                cancellationToken,
                                out string? conversionReason)) {
                            throw new NotSupportedException(conversionReason ?? "Raster image could not be converted to the color and opacity that the output standard requires.");
                        }
                    }
                    colorNote ??= imageStream.ColorNote;
                    if (colorNote != null)
                        opts.AddImageApproximation("page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + " image", colorNote);
                    if (pageOpts.WritesIccBasedRgbImages && imageStream.IccProfile == null && imageStream.DictionarySuffix.Contains("/DeviceRGB")) {
                        imageStream.IccProfile = srgbImageProfile ??= PdfIccProfiles.SrgbIec6196621;
                        imageStream.IccComponents = 3;
                    }

                    if (imageColorTransform == null && !img.IsOpacityData && opts.ImageOptimization is { Enabled: true } optimization &&
                        optimization.Mode != OfficeImageOptimizationMode.Downsample) {
                        TryCompressBilevelScan(img, imageStream, bilevelCache, cancellationToken);
                    }

                    if (img.Interpolate && opts.PdfAIdentification == null) {
                        imageStream.DictionarySuffix += " /Interpolate true";
                        if (imageStream.SoftMask != null) imageStream.SoftMask.DictionarySuffix += " /Interpolate true";
                    }
                    bool keepsDepth = imageStream.BitsPerComponent == 16 && serializationFileVersion >= PdfFileVersion.Pdf15;
                    if (sourceBits > 8 && !keepsDepth && !img.IsOpacityData)
                        opts.AddImageApproximation("page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + " image",
                            OfficeDeepSamples.ReducedMessage(sourceBits) +
                            (serializationFileVersion < PdfFileVersion.Pdf15 ? " PDF 1.4 allows no more." : string.Empty));
                    img.Orientation = imageStream.Orientation;
                    int imgId = EnsureImageXObject(imageStream);
                    if (!pageImageResourceNames.TryGetValue(imgId, out string? name)) {
                        name = "/Im" + (pageImageResourceNames.Count + 1).ToString(CultureInfo.InvariantCulture);
                        pageImageResourceNames[imgId] = name;
                        xobjects.Add((name, imgId));
                    }

                    img.ObjectId = imgId;
                    img.Name = name;
                }
            }

            foreach (SvgFormXObject form in page.SvgForms) EnsureSvgFormResource(form, pageOpts, xobjects);

            Dictionary<string, int>? effectIndexes = IndexInlineEffectGroupTokens(page.EffectGroups);
            if (page.EffectGroups.Count > 0) {
                ShareIdenticalEffectGroups(page.EffectGroups, layout, cancellationToken);
                for (int effectIndex = 0; effectIndex < page.EffectGroups.Count; effectIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    PageEffectGroup effect = page.EffectGroups[effectIndex];
                    if (effect.SoftMask != null) {
                        bool luminosityMask = effect.SoftMaskMode == OfficeSoftMaskMode.Luminosity;
                        int maskStateId = AddObject(objects, "<< /Type /ExtGState /ca 1 /CA 1 /BM /Normal /SMask << /S /" +
                            (luminosityMask ? "Luminosity" : "Alpha") + " /G " +
                            effect.SoftMask.ObjectId.ToString(CultureInfo.InvariantCulture) + " 0 R" +
                            (luminosityMask ? " /BC [0 0 0]" : string.Empty) + " >> >>");
                        effect.MaskGraphicsStateName = "GM" + (effectIndex + 1).ToString(CultureInfo.InvariantCulture);
                        graphicsStates.Add(("/" + effect.MaskGraphicsStateName, maskStateId));
                    }
                    if (effect.SharedForm != null) {
                        effect.Name = effect.SharedForm.Name;
                        effect.ObjectId = effect.SharedForm.ObjectId;
                        continue;
                    }
                    string effectContent = ReplaceInlineImageDrawTokens(layout.ReadContent(effect.Content), page.Images);
                    effectContent = ReplaceInlineEffectGroupTokens(effectContent, page.EffectGroups, effectIndex, effectIndexes);
                    PdfPrintColorTransform? effectColorTransform = pageOpts.ConvertVectorColorsToPdfXPrintCondition && !effect.IsOpacityData
                        ? GetPrintColorTransform(pageOpts)
                        : null;
                    if (effectColorTransform != null) {
                        effectContent = effectColorTransform.NormalizeGeneratedContent(effectContent, cancellationToken);
                    }
                    effect.MarkedContentIds.Clear();
                    effect.MarkedContentIds.AddRange(ExtractMarkedContentIds(effectContent));
                    if (markInfo && effect.MarkedContentIds.Count > 0 && !effect.StructParentIndex.HasValue) {
                        effect.StructParentIndex = nextStructParentIndex++;
                    }
                    HashSet<string> effectResourceNames = CollectPdfResourceNames(effectContent);
                    byte[] effectBytes = PdfEncoding.Latin1GetBytes(effectContent);
                    string dictionary = PdfTransparencyGroupDictionaryBuilder.BuildStreamDictionary(
                        effect.BoundsLeft,
                        effect.BoundsBottom,
                        effect.BoundsRight,
                        effect.BoundsTop,
                        effectBytes.Length,
                        FilterPdfResources(effectResourceNames, fontResources),
                        FilterPdfResources(effectResourceNames, xobjects),
                        FilterPdfResources(effectResourceNames, graphicsStates),
                        FilterPdfResources(effectResourceNames, shadings),
                        effect.StructParentIndex,
                        deviceRgbColorSpace: effect.IsOpacityData,
                        transparencyGroup: NeedsTransparencyGroup(effect, pageOpts));
                    int effectId = effect.TilingPattern != null
                        ? AddTilingPatternForm(objects, effect, effectContent, fontResources, xobjects, graphicsStates, shadings, NeedsTransparencyGroup(effect, pageOpts))
                        : AddStreamObject(objects, dictionary, effectBytes);
                    effect.Name = "/Fx" + (effectIndex + 1).ToString(CultureInfo.InvariantCulture);
                    effect.ObjectId = effectId;
                    xobjects.Add((effect.Name, effectId));
                }
            }

            if (markInfo) AssignStructParentIndex(page, ref nextStructParentIndex);

            PdfPrintColorTransform? pageColorTransform = pageOpts.ConvertVectorColorsToPdfXPrintCondition
                ? GetPrintColorTransform(pageOpts)
                : null;
            if (watermarkText != null) watermarkText = ReplaceInlineImageDrawTokens(watermarkText, page.Images);
            string? textWatermarkXObject = watermarkGroup && watermarkText != null
                ? CreateTextWatermarkGroup(objects, pageOpts, watermarkText, fontResources, xobjects, graphicsStates, pageColorTransform, cancellationToken)
                : null;
            string pageBackgroundContent = BuildPageBackground(page, pageOpts, pageBackgroundShapeContent, watermarkGroup ? null : watermarkText, textWatermarkGraphicsStateName, pageBorder, pageBorderGraphicsStateName, markInfo, textWatermarkXObject);
            bool flattenVisualAnnotations = opts.FlattenVisualAnnotations;

            // Only the first contentLength bytes of contentBytes belong to the page; the buffer may be a pooled one.
            byte[] contentBytes;
            int contentLength;
            PdfPageContentBytes? joinedContent = null;
            byte[]? precompressedContent = null;
            List<(string Name, int Id)> usedFontResources;
            List<(string Name, int Id)> usedXObjectResources;
            List<(string Name, int Id)> usedGraphicsStateResources;
            List<(string Name, int Id)> usedShadingResources;

            string contentPrefix = pageBackgroundContent + WrapArtifactContent(headerFooterShapeContent, markInfo, "/Type /Pagination");
            if (headerText != null)
                contentPrefix += WrapArtifactContent(ReplaceInlineImageDrawTokens(headerText, page.Images), markInfo, "/Type /Pagination /Subtype /Header");
            string contentSuffix = footerText == null ? string.Empty
                : WrapArtifactContent(ReplaceInlineImageDrawTokens(footerText, page.Images), markInfo, "/Type /Pagination /Subtype /Footer");

            // When a page has no images of its own layer, effects, flattened annotations or colour transform, the
            // assembled content stream is the background and header, the content layout produced, and the footer.
            // If all are pure ASCII (matching the ASCII.GetBytes used below), concatenating the stored bytes
            // gives the assembled bytes, so skip the bytes -> string decode, the string assembly and the
            // string -> bytes re-encode. A prefix ending in white space cannot join a resource name with
            // the layout content, so the page's names are the union of both parts' names. Images that draw in
            // place only replace their tokens, which works on the stored bytes as well.
            if (page.Images.TrueForAll(static image => image.IsBackgroundDecoration || !string.IsNullOrEmpty(image.InlineDrawToken)) &&
                page.ContentTransform == null && page.OverlayContent == null && page.ForegroundContent == null &&
                page.EffectGroups.Count == 0 &&
                !flattenVisualAnnotations &&
                pageColorTransform == null &&
                IsAsciiPrefix(contentPrefix) &&
                IsAsciiText(contentSuffix) &&
                IsAsciiContent(pageContentBytes.Buffer, pageContentBytes.Length)) {
                HashSet<string> contentResourceNames = pageResourceNames;
                bool contentChanged = false;
                contentBytes = pageContentBytes.Buffer;
                contentLength = pageContentBytes.Length;
                if (page.Images.Count > 0) {
                    byte[] drawnContentBytes = ReplaceInlineImageDrawTokens(contentBytes, contentLength, page.Images);
                    contentChanged = !ReferenceEquals(drawnContentBytes, contentBytes);
                    if (contentChanged) {
                        contentBytes = drawnContentBytes;
                        contentLength = drawnContentBytes.Length;
                    }
                    // The draws name their images, and an image's own SVG content uses names the page may not.
                    contentResourceNames = pageResourceNames = CollectPdfResourceNames(contentBytes, contentLength);
                }
                // The page was compressed when it finished, after the same prefix this stream places before it.
                if (!contentChanged && contentSuffix.Length == 0 && opts.CompressContentStreams && layout.TryTakeCompressedContent(page.Content, contentPrefix, out byte[] compressed))
                    precompressedContent = compressed;
                if (contentPrefix.Length > 0 || contentSuffix.Length > 0) {
                    byte[] prefixBytes = Encoding.ASCII.GetBytes(contentPrefix);
                    byte[] suffixBytes = Encoding.ASCII.GetBytes(contentSuffix);
                    joinedContent = PdfPageContentBytes.Rent(prefixBytes.Length + contentLength + suffixBytes.Length);
                    Buffer.BlockCopy(prefixBytes, 0, joinedContent.Buffer, 0, prefixBytes.Length);
                    Buffer.BlockCopy(contentBytes, 0, joinedContent.Buffer, prefixBytes.Length, contentLength);
                    Buffer.BlockCopy(suffixBytes, 0, joinedContent.Buffer, prefixBytes.Length + contentLength, suffixBytes.Length);
                    contentBytes = joinedContent.Buffer;
                    contentLength = joinedContent.Length;
                    if (suffixBytes.Length > 0) {
                        // Nothing keeps a footer apart from the last name of the content, so the joined bytes are read.
                        contentResourceNames = CollectPdfResourceNames(contentBytes, contentLength);
                    } else {
                        contentResourceNames = CollectPdfResourceNames(prefixBytes, prefixBytes.Length);
                        contentResourceNames.UnionWith(pageResourceNames);
                    }
                }
                usedFontResources = FilterPdfResources(contentResourceNames, fontResources);
                usedXObjectResources = FilterPdfResources(contentResourceNames, xobjects);
                usedGraphicsStateResources = FilterPdfResources(contentResourceNames, graphicsStates);
                usedShadingResources = FilterPdfResources(contentResourceNames, shadings);
            } else {
                string pageLayoutContent = layout.ReadContent(page.Content);
                string contentStr = contentPrefix;
                string pageContent = ReplaceInlineImageDrawTokens(pageLayoutContent, page.Images);
                contentStr += ReplaceInlineEffectGroupTokens(pageContent, page.EffectGroups, page.EffectGroups.Count, effectIndexes);
                var foregroundImages = new StringBuilder();
                if (page.Images.Count > 0) {
                    var sbImgs = new StringBuilder();
                    // OrderBy is stable: equal foreground layers retain document traversal order.
                    foreach (var img in page.Images.OrderBy(static image => image.ForegroundZOrder)) {
                        if (img.IsBackgroundDecoration || !string.IsNullOrEmpty(img.InlineDrawToken)) {
                            continue;
                        }

                        StringBuilder target = img.IsForeground ? foregroundImages : sbImgs;
                        AppendPageImageDraw(target, img);
                        if (img.DebugBox) {
                            DrawRowRect(target, global::OfficeIMO.OfficeColor.FromNormalizedRgb(1D, 0D, 1D), 0.6D, img.X, img.Y, img.W, img.H, markInfo);
                        }
                    }

                    contentStr += sbImgs.ToString();
                }
                contentStr += contentSuffix;
                if (page.ForegroundContent is { } foregroundHandle)
                    contentStr += ReplaceInlineEffectGroupTokens(ReplaceInlineImageDrawTokens(layout.ReadContent(foregroundHandle), page.Images),
                        page.EffectGroups, page.EffectGroups.Count, effectIndexes);
                contentStr += foregroundImages.ToString();
                string? overlayContent = page.OverlayContent is { } overlayHandle
                    ? ReplaceInlineEffectGroupTokens(ReplaceInlineImageDrawTokens(layout.ReadContent(overlayHandle), page.Images),
                        page.EffectGroups, page.EffectGroups.Count, effectIndexes)
                    : null;
                if (overlayContent != null) {
                    if (contentStr.Length > 0 && contentStr[contentStr.Length - 1] != '\n') contentStr += "\n";
                    contentStr += overlayContent;
                }
                if (page.ContentTransform is { } contentTransform) {
                    // The page and the overlay drawn over it are scaled into place together.
                    var scaled = new StringBuilder(contentStr.Length + 64);
                    ContentStreamBuilder.AppendGraphicsSave(scaled);
                    ContentStreamBuilder.AppendGraphicsTransform(scaled, contentTransform);
                    scaled.Append(contentStr);
                    if (contentStr.Length > 0 && contentStr[contentStr.Length - 1] != '\n') scaled.Append('\n');
                    ContentStreamBuilder.AppendGraphicsRestore(scaled);
                    contentStr = scaled.ToString();
                }
                if (flattenVisualAnnotations) {
                    contentStr += BuildFlattenedVisualAnnotationContent(
                        page,
                        pageOpts,
                        objects,
                        xobjects,
                        EnsureFont,
                        EnsureFormHelveticaFont,
                        markInfo,
                        pageColorTransform,
                        cancellationToken);
                }

                if (pageColorTransform != null) {
                    contentStr = pageColorTransform.NormalizeGeneratedContent(contentStr, cancellationToken);
                }

                contentBytes = Encoding.ASCII.GetBytes(contentStr);
                contentLength = contentBytes.Length;
                HashSet<string> contentResourceNames = CollectPdfResourceNames(contentStr);
                usedFontResources = FilterPdfResources(contentResourceNames, fontResources);
                usedXObjectResources = FilterPdfResources(contentResourceNames, xobjects);
                usedGraphicsStateResources = FilterPdfResources(contentResourceNames, graphicsStates);
                usedShadingResources = FilterPdfResources(contentResourceNames, shadings);
            }

            // An uncompressed stream keeps the array it is given, so it gets its own copy of a buffer on loan.
            bool contentOnLoan = joinedContent != null || ReferenceEquals(contentBytes, pageContentBytes.Buffer);
            int contentId = !opts.CompressContentStreams
                ? AddStreamObject(objects, contentOnLoan ? contentBytes.AsSpan(0, contentLength).ToArray() : contentBytes)
                : AddCompressedFlateStreamObject(objects, precompressedContent ?? PdfFlateEncoder.Compress(contentBytes, contentLength, cancellationToken));
            joinedContent?.Dispose();
            // Annotations (links and form widgets)
            var pageAnnotIds = new List<int>();
            if (page.Annotations.Count > 0) {
                foreach (var a in page.Annotations) {
                    if (markInfo && !a.IsArtifact && !a.StructParentIndex.HasValue) {
                        a.StructParentIndex = nextStructParentIndex++;
                    }

                    // PDF 1.4 links have no corners, only their rectangle. Other readers of that age ignore the entry; PDF/A-1 goes without it.
                    PdfHighlightQuad? quad = pdfA1Output ? null : a.Quad;
                    string annot;
                    if (!string.IsNullOrEmpty(a.Uri)) {
                        annot = PdfAnnotationDictionaryBuilder.BuildUriLinkAnnotation(a.X1, a.Y1, a.X2, a.Y2, a.Uri!, a.Contents, a.StructParentIndex, quad);
                    } else if (!string.IsNullOrEmpty(a.DestinationName)) {
                        annot = PdfAnnotationDictionaryBuilder.BuildGoToNamedDestinationLinkAnnotation(a.X1, a.Y1, a.X2, a.Y2, a.DestinationName!, a.Contents, a.StructParentIndex, quad: quad);
                    } else {
                        throw new ArgumentException("PDF link annotations require a URI or named destination target.");
                    }

                    // Structure object IDs are assigned after page annotations. Reserve named
                    // links so a forward-only store materializes each annotation just once.
                    int annId = structuredDestinations && !string.IsNullOrEmpty(a.DestinationName)
                        ? ReserveObject(objects) : AddObject(objects, annot);
                    a.ObjectId = annId;
                    if (markInfo && a.StructParentIndex.HasValue) {
                        if (!a.StructElementIndex.HasValue && a.LinkedImage?.StructElementIndex.HasValue == true) {
                            a.StructElementIndex = a.LinkedImage.StructElementIndex;
                        }

                        if (a.StructElementIndex.HasValue &&
                            a.StructElementIndex.Value >= 0 &&
                            a.StructElementIndex.Value < page.StructElements.Count) {
                            AttachAnnotationToStructElement(page.StructElements[a.StructElementIndex.Value], annId, a.StructParentIndex.Value);
                        } else {
                            page.StructElements.Add(new PageStructElement {
                                StructureType = "Link",
                                ParentElement = a.StructureParentElement,
                                AnnotationObjectId = annId,
                                AnnotationStructParentIndex = a.StructParentIndex
                            });
                        }
                    }

                    pageAnnotIds.Add(annId);
                }
            }
            if (page.TextAnnotations.Count > 0) {
                foreach (var annotation in page.TextAnnotations) {
                    AnnotationStructureReference? annotationStructureReference = RegisterAnnotationStructureReference(page, markInfo && !annotation.IsArtifact, ref nextStructParentIndex, "Annot");
                    string annot = PdfAnnotationDictionaryBuilder.BuildTextAnnotation(
                        annotation.X1,
                        annotation.Y1,
                        annotation.X2,
                        annotation.Y2,
                        annotation.Contents,
                        annotation.Icon,
                        annotation.Color,
                        annotation.Open,
                        annotationStructureReference?.StructParentIndex);
                    int annId = AddObject(objects, annot);
                    annotation.ObjectId = annId;
                    CompleteAnnotationStructureReference(page, annotationStructureReference, annId);
                    pageAnnotIds.Add(annId);
                }
            }
            if (!flattenVisualAnnotations && page.FreeTextAnnotations.Count > 0) {
                foreach (var annotation in page.FreeTextAnnotations) {
                    AnnotationStructureReference? annotationStructureReference = RegisterAnnotationStructureReference(page, markInfo && !annotation.IsArtifact, ref nextStructParentIndex, "Annot");
                    double appearanceWidth = annotation.X2 - annotation.X1;
                    double appearanceHeight = annotation.Y2 - annotation.Y1;
                    string appearanceContent = BuildFreeTextAnnotationAppearanceContent(
                        annotation,
                        appearanceWidth,
                        appearanceHeight,
                        pageOpts,
                        EnsureFont,
                        out IReadOnlyList<(string Name, int Id)> appearanceFontResources);
                    byte[] appearanceBytes = PdfEncoding.Latin1GetBytes(appearanceContent);
                    string appearanceDictionary = PdfAnnotationDictionaryBuilder.BuildAppearanceStreamDictionary(appearanceWidth, appearanceHeight, appearanceBytes.Length, appearanceFontResources);
                    int appearanceId = AddStreamObject(objects, appearanceDictionary, appearanceBytes);
                    string annot = PdfAnnotationDictionaryBuilder.BuildFreeTextAnnotation(
                        annotation.X1,
                        annotation.Y1,
                        annotation.X2,
                        annotation.Y2,
                        annotation.Contents,
                        annotation.FontSize,
                        annotation.TextColor,
                        annotation.BorderColor,
                        annotation.BorderWidth,
                        annotation.FillColor,
                        appearanceId,
                        annotationStructureReference?.StructParentIndex);
                    int annId = AddObject(objects, annot);
                    annotation.ObjectId = annId;
                    CompleteAnnotationStructureReference(page, annotationStructureReference, annId);
                    pageAnnotIds.Add(annId);
                }
            }
            if (!flattenVisualAnnotations && page.HighlightAnnotations.Count > 0) {
                foreach (var annotation in page.HighlightAnnotations) {
                    AnnotationStructureReference? annotationStructureReference = RegisterAnnotationStructureReference(page, markInfo && !annotation.IsArtifact, ref nextStructParentIndex, "Annot");
                    double appearanceWidth = annotation.X2 - annotation.X1;
                    double appearanceHeight = annotation.Y2 - annotation.Y1;
                    string appearanceContent = PdfAnnotationDictionaryBuilder.BuildHighlightAppearanceContent(appearanceWidth, appearanceHeight, annotation.GetAppearanceQuads(), annotation.Color);
                    byte[] appearanceBytes = PdfEncoding.Latin1GetBytes(appearanceContent);
                    string appearanceDictionary = PdfAnnotationDictionaryBuilder.BuildAppearanceStreamDictionary(appearanceWidth, appearanceHeight, appearanceBytes.Length, usesHighlightBlendMode: true);
                    int appearanceId = AddStreamObject(objects, appearanceDictionary, appearanceBytes);
                    string annot = PdfAnnotationDictionaryBuilder.BuildHighlightAnnotation(
                        annotation.X1,
                        annotation.Y1,
                        annotation.X2,
                        annotation.Y2,
                        annotation.Contents,
                        annotation.Color,
                        appearanceId,
                        annotationStructureReference?.StructParentIndex,
                        annotation.Quad);
                    int annId = AddObject(objects, annot);
                    annotation.ObjectId = annId;
                    CompleteAnnotationStructureReference(page, annotationStructureReference, annId);
                    pageAnnotIds.Add(annId);
                }
            }
            if (page.FormFields.Count > 0) {
                foreach (var field in page.FormFields) {
                    string formField;
                    InlineFormSerializationPlan? inlineFormPlan = GetInlineFormSerializationPlan(field, inlineFormPlans, repeatedCheckBoxes, objects, formFieldIds);
                    double appearanceWidth = field.AppearanceWidth;
                    double appearanceHeight = field.AppearanceHeight;
                    if (field.Kind == FormFieldAnnotationKind.RadioButtonGroup) {
                        if (field.RadioWidgets.Count > 0) {
                            string selectedValue = positionedRadioValues[field.Name];
                            if (!positionedRadioPlans.TryGetValue(field.Name, out PositionedRadioButtonSerializationPlan? plan)) {
                                plan = new PositionedRadioButtonSerializationPlan {
                                    ParentFieldId = ReserveObject(objects),
                                    Value = selectedValue,
                                    Style = field.Style
                                };
                                positionedRadioPlans[field.Name] = plan;
                                formFieldIds.Add(plan.ParentFieldId);
                            } else {
                                ValidateCompatibleRadioFieldStyle(plan.Style, field.Style, field.Name);
                            }
                            if (field.Style.IsRequired) plan.Style.IsRequired = true;

                            for (int optionIndex = 0; optionIndex < field.Options.Count; optionIndex++) {
                                string option = field.Options[optionIndex];
                                if (plan.Options.Contains(option, StringComparer.Ordinal)) {
                                    throw new ArgumentException("Canvas radio button options must be unique within one field name.");
                                }
                                RadioButtonWidgetAnnotation widgetFrame = field.RadioWidgets[optionIndex];
                                bool sideways = widgetFrame.Rotation is 90 or 270;
                                double widgetWidth = (sideways ? widgetFrame.Y2 - widgetFrame.Y1 : widgetFrame.X2 - widgetFrame.X1) / widgetFrame.AppearanceScale;
                                double widgetHeight = (sideways ? widgetFrame.X2 - widgetFrame.X1 : widgetFrame.Y2 - widgetFrame.Y1) / widgetFrame.AppearanceScale;
                                string positionedOffAppearance = PdfAcroFormDictionaryBuilder.BuildRadioButtonAppearanceContent(widgetWidth, widgetHeight, selected: false, widgetFrame.Style);
                                byte[] positionedOffBytes = PdfEncoding.Latin1GetBytes(positionedOffAppearance);
                                string positionedOffDictionary = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(widgetWidth, widgetHeight, positionedOffBytes.Length, widgetFrame.Rotation);
                                int positionedOffAppearanceId = AddStreamObject(objects, positionedOffDictionary, positionedOffBytes);
                                string positionedSelectedAppearance = PdfAcroFormDictionaryBuilder.BuildRadioButtonAppearanceContent(widgetWidth, widgetHeight, selected: true, widgetFrame.Style);
                                byte[] positionedSelectedBytes = PdfEncoding.Latin1GetBytes(positionedSelectedAppearance);
                                string positionedSelectedDictionary = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(widgetWidth, widgetHeight, positionedSelectedBytes.Length, widgetFrame.Rotation);
                                int positionedSelectedAppearanceId = AddStreamObject(objects, positionedSelectedDictionary, positionedSelectedBytes);
                                AnnotationStructureReference? widgetStructureReference = RegisterAnnotationStructureReference(page, markInfo, ref nextStructParentIndex, "Form", widgetFrame.StructureParentElementIndex, widgetFrame.StructureParentElement, logicalOrder: widgetFrame.Style.LogicalOrder, reservedElement: widgetFrame.NavigationTarget);
                                string widget = PdfAnnotationDictionaryBuilder.BuildRadioButtonWidgetAnnotation(
                                    widgetFrame.X1,
                                    widgetFrame.Y1,
                                    widgetFrame.X2,
                                    widgetFrame.Y2,
                                    plan.ParentFieldId,
                                    option,
                                    selectedValue,
                                    positionedOffAppearanceId,
                                    positionedSelectedAppearanceId,
                                    ScaleFormWidgetStyle(widgetFrame.Style, widgetFrame.AppearanceScale, widgetFrame.Rotation),
                                    widgetStructureReference?.StructParentIndex);
                                int widgetObjectId = AddObject(objects, widget);
                                CompleteAnnotationStructureReference(page, widgetStructureReference, widgetObjectId);
                                plan.Options.Add(option);
                                plan.ExportValues.Add(field.ExportValues[optionIndex]);
                                plan.WidgetObjectIds.Add(widgetObjectId);
                                pageAnnotIds.Add(widgetObjectId);
                            }
                            continue;
                        }

                        int parentFieldId = ReserveObject(objects);
                        double appearanceButtonWidth = field.ButtonSize;
                        double appearanceButtonHeight = field.ButtonSize;
                        string offAppearance = PdfAcroFormDictionaryBuilder.BuildRadioButtonAppearanceContent(appearanceButtonWidth, appearanceButtonHeight, selected: false, field.Style);
                        byte[] offAppearanceBytes = PdfEncoding.Latin1GetBytes(offAppearance);
                        string offAppearanceDictionary = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(appearanceButtonWidth, appearanceButtonHeight, offAppearanceBytes.Length, field.WidgetRotation);
                        int offAppearanceId = AddStreamObject(objects, offAppearanceDictionary, offAppearanceBytes);

                        string selectedAppearance = PdfAcroFormDictionaryBuilder.BuildRadioButtonAppearanceContent(appearanceButtonWidth, appearanceButtonHeight, selected: true, field.Style);
                        byte[] selectedAppearanceBytes = PdfEncoding.Latin1GetBytes(selectedAppearance);
                        string selectedAppearanceDictionary = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(appearanceButtonWidth, appearanceButtonHeight, selectedAppearanceBytes.Length);
                        int selectedAppearanceId = AddStreamObject(objects, selectedAppearanceDictionary, selectedAppearanceBytes);

                        var widgetObjectIds = new List<int>(field.Options.Count);
                        for (int optionIndex = 0; optionIndex < field.Options.Count; optionIndex++) {
                            AnnotationStructureReference? widgetStructureReference = RegisterAnnotationStructureReference(page, markInfo, ref nextStructParentIndex, "Form", field.StructureParentElementIndex, field.StructureParentElement, logicalOrder: field.Style.LogicalOrder, reservedElement: optionIndex == 0 ? field.NavigationTarget : null);
                            double widgetTop = field.Y2 - optionIndex * (field.ButtonSize + field.ButtonGap);
                            double widgetBottom = widgetTop - field.ButtonSize;
                            double widgetLeft = field.X1;
                            double widgetRight = field.X1 + field.ButtonSize;
                            string widget = PdfAnnotationDictionaryBuilder.BuildRadioButtonWidgetAnnotation(
                                widgetLeft,
                                widgetBottom,
                                widgetRight,
                                widgetTop,
                                parentFieldId,
                                field.Options[optionIndex],
                                field.Value,
                                offAppearanceId,
                                selectedAppearanceId,
                                field.Style,
                                widgetStructureReference?.StructParentIndex);
                            int widgetObjectId = AddObject(objects, widget);
                            CompleteAnnotationStructureReference(page, widgetStructureReference, widgetObjectId);
                            widgetObjectIds.Add(widgetObjectId);
                            pageAnnotIds.Add(widgetObjectId);
                        }

                        IReadOnlyList<string>? exportValues = field.ExportValues.Length == 0 ? null : field.ExportValues;
                        ReplaceObject(objects, parentFieldId, PdfAnnotationDictionaryBuilder.BuildRadioButtonFieldDictionary(field.Name, field.Options, field.Value, widgetObjectIds, field.Style, exportValues));
                        formFieldIds.Add(parentFieldId);
                        continue;
                    }

                    AnnotationStructureReference? formWidgetStructureReference = RegisterAnnotationStructureReference(page, markInfo, ref nextStructParentIndex, "Form", field.StructureParentElementIndex, field.StructureParentElement, logicalOrder: field.Style.LogicalOrder, reservedElement: field.NavigationTarget);
                    if (field.Kind == FormFieldAnnotationKind.CheckBox) {
                        bool hasOffGlyph = TryBuildInlineCheckBoxAppearance(field, false, page, pageOpts, EnsureFont, EnsureNamedFont,
                            out string offAppearance, out IReadOnlyList<(string Name, int Id)> offFonts);
                        if (!hasOffGlyph) offAppearance = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceContent(appearanceWidth, appearanceHeight, selected: false, field.Style);
                        byte[] offAppearanceBytes = PdfEncoding.Latin1GetBytes(offAppearance);
                        string offAppearanceDictionary = hasOffGlyph
                            ? PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceStreamDictionary(appearanceWidth, appearanceHeight, offFonts, offAppearanceBytes.Length, field.WidgetRotation)
                            : PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(appearanceWidth, appearanceHeight, offAppearanceBytes.Length, field.WidgetRotation);
                        int offAppearanceId = AddStreamObject(objects, offAppearanceDictionary, offAppearanceBytes);

                        bool hasCheckedGlyph = TryBuildInlineCheckBoxAppearance(field, true, page, pageOpts, EnsureFont, EnsureNamedFont,
                            out string checkedAppearance, out IReadOnlyList<(string Name, int Id)> checkedFonts);
                        if (!hasCheckedGlyph) checkedAppearance = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceContent(appearanceWidth, appearanceHeight, selected: true, field.Style);
                        byte[] checkedAppearanceBytes = PdfEncoding.Latin1GetBytes(checkedAppearance);
                        string checkedAppearanceDictionary = hasCheckedGlyph
                            ? PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceStreamDictionary(appearanceWidth, appearanceHeight, checkedFonts, checkedAppearanceBytes.Length, field.WidgetRotation)
                            : PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(appearanceWidth, appearanceHeight, checkedAppearanceBytes.Length, field.WidgetRotation);
                        int checkedAppearanceId = AddStreamObject(objects, checkedAppearanceDictionary, checkedAppearanceBytes);

                        formField = PdfAnnotationDictionaryBuilder.BuildCheckBoxWidgetAnnotation(field.X1, field.Y1, field.X2, field.Y2, field.Name, field.IsChecked, field.CheckedValueName, offAppearanceId, checkedAppearanceId, ScaleFormWidgetStyle(field.Style, field.AppearanceScale, field.WidgetRotation), formWidgetStructureReference?.StructParentIndex, field.ExportValue, inlineFormPlan?.ParentFieldId);
                    } else if (field.Kind == FormFieldAnnotationKind.Choice) {
                        string appearanceContent;
                        IReadOnlyList<(string Name, int Id)> appearanceFontResources;
                        IReadOnlyList<PdfFormFieldOption> appearanceOptions;
                        IReadOnlyList<string> selectedValues;
                        IReadOnlyList<int> selectedIndices;
                        int? topIndex;
                        if (field.InlineAppearance != null) {
                            appearanceContent = BuildInlineFormAppearanceContent(field, pageOpts, EnsureFont, EnsureNamedFont, out appearanceFontResources);
                            appearanceOptions = field.ChoiceOptions.Count > 0 ? field.ChoiceOptions
                                : field.Options.Select(option => new PdfFormFieldOption(option, option)).ToArray();
                            selectedValues = field.Values;
                            selectedIndices = field.SelectedIndices;
                            topIndex = null;
                        } else {
                            appearanceContent = BuildChoiceFieldAppearanceContent(appearanceWidth, appearanceHeight,
                                field, pageOpts, EnsureFont, out appearanceFontResources, out appearanceOptions,
                                out selectedValues, out selectedIndices, out topIndex);
                        }
                        byte[] appearanceBytes = PdfEncoding.Latin1GetBytes(appearanceContent);
                        string appearanceDictionary = PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceStreamDictionary(appearanceWidth, appearanceHeight, appearanceFontResources, appearanceBytes.Length, field.WidgetRotation);
                        int appearanceId = AddStreamObject(objects, appearanceDictionary, appearanceBytes);
                        inlineFormPlan?.CaptureChoiceData(appearanceOptions, selectedValues, selectedIndices, topIndex);
                        formField = field.ChoiceOptions.Count > 0
                            ? PdfAnnotationDictionaryBuilder.BuildChoiceFieldWidgetAnnotation(
                                field.X1, field.Y1, field.X2, field.Y2, field.Name, appearanceOptions, selectedValues, field.FontSize * field.AppearanceScale,
                                appearanceId, field.IsComboBox, field.AllowsMultipleSelection, ScaleFormWidgetStyle(field.Style, field.AppearanceScale, field.WidgetRotation),
                                formWidgetStructureReference?.StructParentIndex, selectedIndices, topIndex, parentObjectId: inlineFormPlan?.ParentFieldId)
                            : PdfAnnotationDictionaryBuilder.BuildChoiceFieldWidgetAnnotation(
                                field.X1, field.Y1, field.X2, field.Y2, field.Name, field.Options, selectedValues, field.FontSize * field.AppearanceScale,
                                appearanceId, field.IsComboBox, field.AllowsMultipleSelection, ScaleFormWidgetStyle(field.Style, field.AppearanceScale, field.WidgetRotation),
                                formWidgetStructureReference?.StructParentIndex, selectedIndices, topIndex, parentObjectId: inlineFormPlan?.ParentFieldId);
                    } else if (field.Kind == FormFieldAnnotationKind.Signature) {
                        byte[] appearanceBytes = PdfEncoding.Latin1GetBytes(PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceContent(appearanceWidth, appearanceHeight, selected: false, field.Style));
                        string appearanceDictionary = PdfAcroFormDictionaryBuilder.BuildCheckBoxAppearanceStreamDictionary(appearanceWidth, appearanceHeight, appearanceBytes.Length, field.WidgetRotation);
                        int appearanceId = AddStreamObject(objects, appearanceDictionary, appearanceBytes);
                        formField = PdfAnnotationDictionaryBuilder.BuildSignatureFieldWidgetAnnotation(field.X1, field.Y1, field.X2, field.Y2, field.Name, appearanceId, ScaleFormWidgetStyle(field.Style, field.AppearanceScale, field.WidgetRotation), formWidgetStructureReference?.StructParentIndex);
                    } else {
                        IReadOnlyList<(string Name, int Id)> appearanceFontResources;
                        string appearanceContent = field.InlineAppearance != null
                            ? BuildInlineFormAppearanceContent(field, pageOpts, EnsureFont, EnsureNamedFont, out appearanceFontResources)
                            : BuildFormFieldTextAppearanceContent(appearanceWidth, appearanceHeight,
                                field.AppearanceValue ?? field.Value, field.FontSize, field.AppearanceStyle ?? field.Style,
                                pageOpts, EnsureFont, out appearanceFontResources);
                        byte[] appearanceBytes = PdfEncoding.Latin1GetBytes(appearanceContent);
                        string appearanceDictionary = PdfAcroFormDictionaryBuilder.BuildTextFieldAppearanceStreamDictionary(appearanceWidth, appearanceHeight, appearanceFontResources, appearanceBytes.Length, field.WidgetRotation);
                        int appearanceId = AddStreamObject(objects, appearanceDictionary, appearanceBytes);
                        formField = PdfAnnotationDictionaryBuilder.BuildTextFieldWidgetAnnotation(field.X1, field.Y1, field.X2, field.Y2, field.Name, field.Value, field.FontSize * field.AppearanceScale, appearanceId, ScaleFormWidgetStyle(field.Style, field.AppearanceScale, field.WidgetRotation), formWidgetStructureReference?.StructParentIndex, parentObjectId: inlineFormPlan?.ParentFieldId);
                    }

                    int formFieldId = AddObject(objects, formField);
                    CompleteAnnotationStructureReference(page, formWidgetStructureReference, formFieldId);
                    pageAnnotIds.Add(formFieldId);
                    if (inlineFormPlan == null) formFieldIds.Add(formFieldId);
                    else inlineFormPlan.WidgetObjectIds.Add(formFieldId);
                }
            }
            // Page object
            int pageId = AddObject(objects,
                PdfPageDictionaryBuilder.BuildGeneratedPageDictionary(
                    pagesId,
                    pageOpts.PageWidth.ToPoints(),
                    pageOpts.PageHeight.ToPoints(),
                    contentId,
                    usedFontResources,
                    usedXObjectResources,
                    usedGraphicsStateResources,
                    usedShadingResources,
                    pageAnnotIds,
                    page.StructParentIndex,
                    useStructureTabOrder: markInfo,
                    properties: page.Layers
                        .Distinct()
                        .Select(definition => ("/" + definition.ResourceName, optionalContentGroupIds[definition]))
                        .ToList(),
                    printProductionPageBoxes: pageOpts.PrintProductionPageBoxesSnapshot,
                    placement: pageOpts.TextPlacement));
            pageIds.Add(pageId);
        }

        foreach (KeyValuePair<string, PositionedRadioButtonSerializationPlan> entry in positionedRadioPlans) {
            PositionedRadioButtonSerializationPlan plan = entry.Value;
            ReplaceObject(objects, plan.ParentFieldId, PdfAnnotationDictionaryBuilder.BuildRadioButtonFieldDictionary(entry.Key, plan.Options, plan.Value, plan.WidgetObjectIds, plan.Style, plan.ExportValues));
        }

        foreach (InlineFormSerializationPlan plan in inlineFormPlans.Values) {
            ReplaceObject(objects, plan.ParentFieldId, BuildInlineFormParentDictionary(plan));
        }

        // Pages tree
        ReplaceObject(objects, pagesId, PdfPageTreeBuilder.BuildPagesDictionary(pageIds));
        IReadOnlyList<PdfEmbeddedFile> embeddedFiles = opts.EmbeddedFileSnapshots;
        List<(string FileName, int FileSpecId)> structureFileEntries = BuildStructureAssociatedFiles(objects, layout.Pages, embeddedFiles, cancellationToken);
        // Tagged output carries the basics assistive technology reads first, with or without a PDF/UA profile:
        // the document language, XMP metadata and the title shown in the window.
        string? catalogLanguage = opts.Language ?? (markInfo ? PdfCreateOptions.DefaultTaggedLanguage : null);
        if (markInfo) {
            BuildGeneratedStructTree(objects, layout.Pages, pageIds, structTreeRootId, catalogLanguage, pdf20: serializationFileVersion >= PdfFileVersion.Pdf20, pdf14Types: pdfA1Output);
        }

        bool requireStructureDestinations = opts.ComplianceProfile == PdfComplianceProfile.PdfUa2;
        if (structuredDestinations) CompleteStructureDestinations(objects, layout.Pages, requireStructureDestinations);
        int outlinesId = BuildOutlines(objects, layout.Pages, pageIds, opts.OutlineExpansionLevelSnapshot, structuredDestinations, requireStructureDestinations);
        int namedDestinationsId = BuildNamedDestinations(objects, layout.Pages, pageIds, structuredDestinations);
        int acroFormId = 0;
        if (formFieldIds.Count > 0) {
            acroFormId = AddObject(objects, PdfAcroFormDictionaryBuilder.BuildAcroFormDictionary(formFieldIds, EnsureFormHelveticaFont(opts), opts.AcroFormDefaultTextAlignmentSnapshot));
        }

        int metadataId = 0;
        PdfAIdentification? pdfAIdentification = opts.PdfAIdentificationSnapshot;
        PdfUaIdentification? pdfUaIdentification = opts.PdfUaIdentificationSnapshot;
        PdfXIdentification? pdfXIdentification = opts.PdfXIdentificationSnapshot;
        PdfXProductionMetadata? pdfXProductionMetadata = opts.PdfXProductionMetadataSnapshot;
        PdfElectronicInvoiceMetadata? electronicInvoiceMetadata = opts.ElectronicInvoiceMetadataSnapshot;
        if (opts.IncludeXmpMetadata || markInfo || pdfAIdentification != null || pdfUaIdentification != null || electronicInvoiceMetadata != null || pdfXIdentification != null || pdfXProductionMetadata != null) {
            byte[] xmpMetadata = PdfXmpMetadataBuilder.Build(title, author, subject, keywords, pdfAIdentification, pdfUaIdentification, electronicInvoiceMetadata, pdfXIdentification, pdfXProductionMetadata, opts.TrappingStatus);
            metadataId = AddStreamObject(
                objects,
                "<< /Type /Metadata /Subtype /XML /Length " + xmpMetadata.Length.ToString(CultureInfo.InvariantCulture) + " >>",
                xmpMetadata);
        }

        int outputIntentId = 0;
        PdfOutputIntent? outputIntent = opts.OutputIntentSnapshot;
        if (outputIntent != null) {
            byte[] iccProfile = outputIntent.IccProfileSnapshot;
            int iccProfileId = AddStreamObject(objects, PdfOutputIntentDictionaryBuilder.BuildIccProfileStreamDictionary(outputIntent, iccProfile.Length), iccProfile);
            outputIntentId = AddObject(objects, PdfOutputIntentDictionaryBuilder.BuildOutputIntentObject(outputIntent, iccProfileId));
        }

        int embeddedFilesNameTreeId = 0;
        var associatedFileIds = new List<int>();
        if (embeddedFiles.Count > 0 || structureFileEntries.Count > 0) {
            var nameTreeEntries = new List<(string FileName, int FileSpecId)>(embeddedFiles.Count);
            foreach (PdfEmbeddedFile embeddedFile in embeddedFiles.OrderBy(file => file.FileName, StringComparer.Ordinal)) {
                byte[] fileBytes = embeddedFile.DataSnapshot;
                int embeddedFileId = AddStreamObject(
                    objects,
                    PdfEmbeddedFileDictionaryBuilder.BuildEmbeddedFileStreamDictionary(embeddedFile, fileBytes, omitUndatedParameters: serializationFileVersion >= PdfFileVersion.Pdf20),
                    fileBytes);
                int fileSpecId = AddObject(objects, PdfEmbeddedFileDictionaryBuilder.BuildFileSpecificationObject(embeddedFile, embeddedFileId));
                nameTreeEntries.Add((embeddedFile.FileName, fileSpecId));
                associatedFileIds.Add(fileSpecId);
            }

            nameTreeEntries.AddRange(structureFileEntries);
            embeddedFilesNameTreeId = AddObject(objects, PdfEmbeddedFileDictionaryBuilder.BuildEmbeddedFilesNameTree(nameTreeEntries));
        }

        int portfolioId = 0;
        PdfPortfolioOptions? portfolio = opts.PortfolioSnapshot;
        if (portfolio != null) {
            portfolioId = AddObject(objects, PdfPortfolioDictionaryBuilder.Build(portfolio, embeddedFiles));
        }

        int pageLabelsId = 0;
        if (opts.IncludePageLabels) {
            IReadOnlyList<PdfPageLabelRange> pageLabelRanges = opts.PageLabelRangeSnapshots;
            if (pageLabelRanges.Count > 0) {
                ValidatePageLabelRanges(pageLabelRanges, layout.Pages.Count);
                pageLabelsId = AddObject(objects, PdfPageLabelDictionaryBuilder.BuildGeneratedPageLabelsDictionary(pageLabelRanges));
            } else if (pageNumberInfos.Count > 0) {
                // The labels follow the numbers the pages show, including sections that restart or change the style.
                bool forLayout = opts.IncludeLayoutPageNumberLabels;
                PdfPageNumberStyle LabelStyle(PdfCreateOptions page) =>
                    forLayout ? page.LayoutPageNumberStyle ?? PdfPageNumberStyle.Arabic : page.PageNumberStyle;
                var labels = new List<PdfPageLabelRange>();
                for (int index = 0; index < pageNumberInfos.Count; index++) {
                    int number = pageNumberInfos[index].PageNumber;
                    PdfCreateOptions pageOptions = layout.Pages[index].Options;
                    PdfPageNumberStyle style = LabelStyle(pageOptions);
                    bool unsupported = forLayout && pageOptions.LayoutPageNumberStyleUnsupported;
                    // A label range counts from one, so a page numbered zero is a range of its own.
                    if (index == 0 || number != pageNumberInfos[index - 1].PageNumber + 1 || number == 1
                        || style != LabelStyle(layout.Pages[index - 1].Options)
                        || unsupported != (forLayout && layout.Pages[index - 1].Options.LayoutPageNumberStyleUnsupported)) {
                        string? prefix = !forLayout ? number == 0 ? opts.PageLabelPrefix + PdfPageNumberFormatter.Format(0, style) : opts.PageLabelPrefix
                            : unsupported ? number == 0 ? PdfCreateOptions.UnsupportedZeroLayoutPageNumberPrefix : PdfCreateOptions.UnsupportedLayoutPageNumberPrefix
                            : number == 0 ? PdfCreateOptions.ZeroLayoutPageNumberPrefix : null;
                        labels.Add(new PdfPageLabelRange(index + 1, style, Math.Max(1, number), prefix) { IsPrefixOnly = !forLayout && number == 0 });
                    }
                }
                pageLabelsId = AddObject(objects, PdfPageLabelDictionaryBuilder.BuildGeneratedPageLabelsDictionary(labels));
            } else {
                pageLabelsId = AddObject(objects, PdfPageLabelDictionaryBuilder.BuildGeneratedPageLabelsDictionary(
                    opts.PageNumberStyle,
                    opts.PageNumberStart,
                    opts.PageLabelPrefix));
            }
        }

        int viewerPreferencesId = 0;
        PdfViewerPreferencesOptions? viewerPreferences = opts.ViewerPreferencesSnapshot;
        if (markInfo && viewerPreferences?.DisplayDocTitle == null) {
            viewerPreferences ??= new PdfViewerPreferencesOptions();
            viewerPreferences.DisplayDocTitle = true;
        }
        if (viewerPreferences != null && viewerPreferences.HasAny) {
            viewerPreferencesId = AddObject(objects, PdfViewerPreferenceDictionaryBuilder.BuildGeneratedViewerPreferencesDictionary(viewerPreferences, layout.Pages.Count));
        }

        string? openAction = null;
        PdfOpenActionOptions? openActionOptions = opts.OpenActionSnapshot;
        if (openActionOptions != null) {
            ValidateOpenAction(openActionOptions, layout.Pages.Count);
            int targetPageIndex = openActionOptions.PageNumber - 1;
            var destination = ResolveOpenActionDestinationCoordinates(openActionOptions, layout.Pages[targetPageIndex]);
            openAction = PdfCatalogDictionaryBuilder.BuildGeneratedOpenActionDestination(
                pageIds[targetPageIndex],
                destination.Top,
                openActionOptions.DestinationMode,
                destination.Left,
                destination.Bottom,
                destination.Right);
            if (structuredDestinations) {
                PageStructElement? target = layout.Pages[targetPageIndex].StructElements.FirstOrDefault();
                if (target?.ObjectId > 0)
                    openAction = "<< /S /GoTo /D " + openAction + " /SD [" + PdfSyntaxEscaper.IndirectReference(target.ObjectId) + " /Fit] >>";
                else if (requireStructureDestinations)
                    throw new InvalidOperationException("PDF/UA-2 opening actions require tagged content on their target page.");
            }
        }

        string? pageMode = opts.CatalogPageModeSnapshot.HasValue
            ? PdfCatalogDictionaryBuilder.GetPageModeName(opts.CatalogPageModeSnapshot.Value)
            : null;
        string? pageLayout = opts.CatalogPageLayoutSnapshot.HasValue
            ? PdfCatalogDictionaryBuilder.GetPageLayoutName(opts.CatalogPageLayoutSnapshot.Value)
            : null;

        // Catalog
        catalogId = AddUnpackedObject(objects, PdfCatalogDictionaryBuilder.BuildGeneratedCatalogDictionary(
            pagesId,
            outlinesId,
            namedDestinationsId,
            acroFormId,
            metadataId,
            outputIntentId,
            catalogLanguage,
            embeddedFilesNameTreeId,
            associatedFileIds,
            pageLabelsId,
            viewerPreferencesId,
            structTreeRootId,
            markInfo,
            openAction,
            pageMode,
            pageLayout,
            opts.CatalogUriBaseSnapshot,
            portfolioId,
            optionalContentPropertiesId));

        // PDF/A-4 keeps descriptive metadata exclusively in XMP (ISO 19005-4, 6.1.3). PDF 2.0 deprecates the dictionary
        // for everything but dates, so PDF/X-6 leaves it out as well.
        if (pdfAIdentification?.Part != 4 && pdfXIdentification?.Version != PdfComplianceProfile.PdfX6.PdfXVersion()) {
            infoId = AddObject(objects, PdfInfoDictionaryBuilder.Build(title, author, subject, keywords, opts.TrappingStatus, pdfXIdentification, pdfXProductionMetadata));
        }
        // Header, footer and watermark text records its glyphs while pages are written, after the first check.
        if (complianceEvidence.UnmappedGlyphs.Count == 0) {
            var unmappedGlyphs = CollectUnmappedGlyphs(complianceEvidence.FontUsages.Concat(runningTextFontUsages));
            if (unmappedGlyphs.Length > 0) {
                complianceEvidence.UnmappedGlyphs = unmappedGlyphs;
                PdfComplianceValidator.ValidateGeneratedDocument(opts, title, complianceEvidence);
            }
        }
        MaterializePendingFontObjects();

        PdfFileVersion effectiveFileVersion = requiresPdf16FileVersion
            ? PdfFileAssembler.RequireAtLeast(serializationFileVersion, PdfFileVersion.Pdf16)
            : serializationFileVersion;
        if (portfolioId > 0) {
            effectiveFileVersion = PdfFileAssembler.RequireAtLeast(effectiveFileVersion, PdfFileVersion.Pdf17);
        }
        if (optionalContentPropertiesId > 0) {
            effectiveFileVersion = PdfFileAssembler.RequireAtLeast(effectiveFileVersion, PdfFileVersion.Pdf15);
        }
        if (forwardOnlyObjects != null) {
            if (effectiveFileVersion > serializationFileVersion) {
                throw new InvalidOperationException(
                    "The generated PDF requires " + effectiveFileVersion +
                    " but the forward-only header was already emitted as " + serializationFileVersion + ".");
            }
            bytesWritten = forwardOnlyObjects.Complete(catalogId, infoId);
            var forwardEvidence = new PdfFileAssemblyBufferEvidence(
                peakRetainedObjectBytes: 0L,
                objectBufferSpilled: false,
                isForwardOnlyObjectSerialization: true,
                largestSerializedObjectBytes: forwardOnlyObjects.LargestSerializedObjectBytes);
            serializationReport = CreateSerializationReport(
                layout,
                forwardEvidence,
                opts,
                pageCount,
                bytesWritten,
                finalArtifactBuffered);
            return forwardBuffer?.ToArray();
        }
        PdfFileForm fileForm = opts.ResolveFileForm(effectiveFileVersion);
        if (outputStream != null) {
            if (opts.MaxGeneratedOutputBytes.HasValue)
                outputStream = new PdfBoundedWriteStream(outputStream, opts.MaxGeneratedOutputBytes,
                    "Generated PDF exceeds the configured output byte limit.");
            bytesWritten = PdfFileAssembler.AssembleWithEvidence(
                outputStream,
                objects,
                catalogId,
                infoId,
                effectiveFileVersion,
                opts.EncryptionSnapshot,
                fileForm,
                opts.ObjectBufferMemoryLimitBytes,
                trailerIdEntry: null,
                cancellationToken,
                out PdfFileAssemblyBufferEvidence bufferEvidence);
            serializationReport = CreateSerializationReport(layout, bufferEvidence, opts, pageCount, bytesWritten, finalArtifactBuffered: false);
            return null;
        }

        if (opts.MaxGeneratedOutputBytes.HasValue) {
            using var boundedBuffer = new PdfChunkedOutputStream();
            using var boundedOutput = new PdfBoundedWriteStream(boundedBuffer, opts.MaxGeneratedOutputBytes,
                "Generated PDF exceeds the configured output byte limit.");
            bytesWritten = PdfFileAssembler.AssembleWithEvidence(
                boundedOutput,
                objects,
                catalogId,
                infoId,
                effectiveFileVersion,
                opts.EncryptionSnapshot,
                fileForm,
                opts.ObjectBufferMemoryLimitBytes,
                trailerIdEntry: null,
                cancellationToken,
                out PdfFileAssemblyBufferEvidence boundedBufferEvidence);
            serializationReport = CreateSerializationReport(layout, boundedBufferEvidence, opts, pageCount,
                bytesWritten, finalArtifactBuffered: true);
            return boundedBuffer.ToArray();
        }
        byte[] bytes = PdfFileAssembler.AssembleWithEvidence(
            objects,
            catalogId,
            infoId,
            effectiveFileVersion,
            opts.EncryptionSnapshot,
            fileForm,
            opts.ObjectBufferMemoryLimitBytes,
            cancellationToken,
            out PdfFileAssemblyBufferEvidence inMemoryBufferEvidence);
        bytesWritten = bytes.LongLength;
        serializationReport = CreateSerializationReport(layout, inMemoryBufferEvidence, opts, pageCount, bytesWritten, finalArtifactBuffered: true);
        return bytes;
    }

    private static PdfSerializationReport CreateSerializationReport(
        LayoutResult layout,
        PdfFileAssemblyBufferEvidence bufferEvidence,
        PdfCreateOptions options,
        int pageCount,
        long bytesWritten,
        bool finalArtifactBuffered) =>
        new PdfSerializationReport(
            pageCount,
            bytesWritten,
            options.PageContentMemoryLimitBytes,
            options.ObjectBufferMemoryLimitBytes,
            layout.PeakRetainedPageContentBytes,
            bufferEvidence.PeakRetainedObjectBytes,
            layout.PageContentSpilled,
            bufferEvidence.ObjectBufferSpilled,
            finalArtifactBuffered,
            sourcePassthrough: false,
            bufferEvidence.IsForwardOnlyObjectSerialization,
            bufferEvidence.LargestSerializedObjectBytes);

    private static string ReplaceInlineImageDrawTokens(string content, IReadOnlyList<PageImage> images) {
        if (string.IsNullOrEmpty(content) || images.Count == 0) {
            return content;
        }

        // One pass over the page for all of its images: a Replace per image copies the whole page once
        // per image. Tokens are unique per page and no image draw contains one, so this is the same text.
        Dictionary<string, PageImage>? byToken = IndexInlineImageDrawTokens(images);
        if (byToken == null) {
            return content;
        }

        const string tokenPrefix = InlineImageDrawTokenPrefix;
        StringBuilder? result = null;
        int copied = 0;
        for (int at = content.IndexOf(tokenPrefix, StringComparison.Ordinal); at >= 0; at = content.IndexOf(tokenPrefix, at + 1, StringComparison.Ordinal)) {
            int end = content.IndexOf('\n', at + tokenPrefix.Length);
            if (end < 0 || !byToken.TryGetValue(content.Substring(at, end + 1 - at), out PageImage? image)) {
                continue;
            }

            result ??= new StringBuilder(content.Length + byToken.Count * 64);
            result.Append(content, copied, at - copied);
            AppendPageImageDraw(result, image);
            copied = end + 1;
            at = end;
        }

        return result == null ? content : result.Append(content, copied, content.Length - copied).ToString();
    }

    /// <summary>The same replacement on ASCII page content that stays in bytes; returns the array it got when nothing changes.</summary>
    private static byte[] ReplaceInlineImageDrawTokens(byte[] content, int contentLength, IReadOnlyList<PageImage> images) {
        Dictionary<string, PageImage>? byToken = IndexInlineImageDrawTokens(images);
        if (byToken == null) return content;

        // Every draw is found first, so the page is copied once into an array of its final size.
        List<(int Start, int End, byte[] Draw)>? draws = null;
        var draw = new StringBuilder();
        int next = 0, length = contentLength;
        // Tokens are comment lines, so only a '%' at the start of a line can belong to one.
        for (int at = Array.IndexOf(content, (byte)'%', 0, contentLength); at >= 0; at = Array.IndexOf(content, (byte)'%', at + 1, contentLength - at - 1)) {
            int start = at - 1;
            if (start < next || content[start] != (byte)'\n') continue;
            int end = Array.IndexOf(content, (byte)'\n', at, contentLength - at);
            if (end < 0) break;
            if (!byToken.TryGetValue(Encoding.ASCII.GetString(content, start, end + 1 - start), out PageImage? image)) continue;

            draw.Clear();
            AppendPageImageDraw(draw, image);
            byte[] drawBytes = Encoding.ASCII.GetBytes(draw.ToString());
            next = end + 1;
            (draws ??= new List<(int Start, int End, byte[] Draw)>(byToken.Count)).Add((start, next, drawBytes));
            length += drawBytes.Length - (next - start);
            at = end;
            if (next >= contentLength) break;
        }

        if (draws == null) return content;
        var result = new byte[length];
        int copied = 0, written = 0;
        foreach ((int start, int end, byte[] drawBytes) in draws) {
            Buffer.BlockCopy(content, copied, result, written, start - copied);
            written += start - copied;
            Buffer.BlockCopy(drawBytes, 0, result, written, drawBytes.Length);
            written += drawBytes.Length;
            copied = end;
        }
        Buffer.BlockCopy(content, copied, result, written, contentLength - copied);
        return result;
    }

    private static Dictionary<string, PageImage>? IndexInlineImageDrawTokens(IReadOnlyList<PageImage> images) {
        Dictionary<string, PageImage>? byToken = null;
        foreach (PageImage image in images) {
            if (string.IsNullOrEmpty(image.InlineDrawToken)) continue;
            byToken ??= new Dictionary<string, PageImage>(StringComparer.Ordinal);
            if (!byToken.ContainsKey(image.InlineDrawToken!)) byToken[image.InlineDrawToken!] = image;
        }
        return byToken;
    }

    private static string ReplaceInlineEffectGroupTokens(string content, IReadOnlyList<PageEffectGroup> effects, int availableCount,
        Dictionary<string, int>? effectIndexes) {
        if (string.IsNullOrEmpty(content) || effectIndexes == null || availableCount <= 0) return content;

        // One pass for all groups: a drawing can hold hundreds, and a Replace per group copies the whole content
        // each time. Tokens are whole lines that no invocation contains, so this is the same text.
        const string tokenPrefix = InlineEffectGroupTokenPrefix;
        StringBuilder? result = null;
        int copied = 0;
        for (int at = content.IndexOf(tokenPrefix, StringComparison.Ordinal); at >= 0; at = content.IndexOf(tokenPrefix, at + 1, StringComparison.Ordinal)) {
            int end = content.IndexOf('\n', at + tokenPrefix.Length);
            if (end < 0) break;
            if (!effectIndexes.TryGetValue(content.Substring(at, end + 1 - at), out int index) || index >= availableCount) continue;
            PageEffectGroup effect = effects[index];
            if (effect.ObjectId <= 0 || string.IsNullOrEmpty(effect.Name)) continue;
            result ??= new StringBuilder(content.Length + 256);
            result.Append(content, copied, at - copied);
            var stream = new ContentStreamBuilder(result).SaveState();
            if (!string.IsNullOrEmpty(effect.GraphicsStateName)) stream.GraphicsState(effect.GraphicsStateName!);
            stream.TransformMatrix(effect.Transform);
            if (effect.MaskGraphicsStateName != null) stream.GraphicsState(effect.MaskGraphicsStateName);
            stream.XObject(effect.Name)
                .RestoreState();
            copied = end + 1;
            at = end;
        }
        return result == null ? content : result.Append(content, copied, content.Length - copied).ToString();
    }

    /// <summary>
    /// Lets groups that paint the same content, such as the tiles of a repeated SVG pattern, draw one Form.
    /// </summary>
    /// <remarks>
    /// Such groups differ only in their bounds, which are the page seen through each group's transform. They never
    /// cut off anything visible, so the shared Form takes the bounds of all its groups. Tiling patterns set their
    /// own bounds as a clip, and marked content belongs to one structure element, so neither is shared.
    /// </remarks>
    private static void ShareIdenticalEffectGroups(List<PageEffectGroup> effects, LayoutResult layout, CancellationToken cancellationToken) {
        if (effects.Count < 2) return;
        const int maximumSharedContentLength = 16 * 1024;
        const int maximumIndexedContentLength = 1024 * 1024;
        int indexedContentLength = 0;
        var firstByContent = new Dictionary<(string Content, bool IsOpacityData), PageEffectGroup>();
        foreach (PageEffectGroup effect in effects) {
            cancellationToken.ThrowIfCancellationRequested();
            if (effect.TilingPattern != null || effect.StructParentIndex.HasValue
                || layout.GetContentLength(effect.Content) > maximumSharedContentLength) continue;
            string content = layout.ReadContent(effect.Content);
            // Nested groups are placed by tokens of their own, so these contents never repeat.
            if (content.Contains(InlineEffectGroupTokenPrefix)
                || content.Contains("/MCID")) continue;
            var key = (content, effect.IsOpacityData);
            if (!firstByContent.TryGetValue(key, out PageEffectGroup? first)) {
                // A page of many different groups keeps only this much text; later new groups draw their own Form.
                if (indexedContentLength + content.Length > maximumIndexedContentLength) continue;
                indexedContentLength += content.Length;
                firstByContent.Add(key, effect);
                continue;
            }
            effect.SharedForm = first;
            first.BoundsLeft = Math.Min(first.BoundsLeft, effect.BoundsLeft);
            first.BoundsBottom = Math.Min(first.BoundsBottom, effect.BoundsBottom);
            first.BoundsRight = Math.Max(first.BoundsRight, effect.BoundsRight);
            first.BoundsTop = Math.Max(first.BoundsTop, effect.BoundsTop);
        }
    }

    private static Dictionary<string, int>? IndexInlineEffectGroupTokens(IReadOnlyList<PageEffectGroup> effects) {
        if (effects.Count == 0) return null;
        var byToken = new Dictionary<string, int>(effects.Count, StringComparer.Ordinal);
        for (int index = 0; index < effects.Count; index++) {
            string token = effects[index].Token;
            if (!string.IsNullOrEmpty(token) && !byToken.ContainsKey(token)) byToken.Add(token, index);
        }
        return byToken;
    }

    private static List<int> ExtractMarkedContentIds(string content) {
        var ids = new List<int>();
        const string marker = "/MCID";
        int searchIndex = 0;
        while ((searchIndex = content.IndexOf(marker, searchIndex, StringComparison.Ordinal)) >= 0) {
            int valueStart = searchIndex + marker.Length;
            while (valueStart < content.Length && char.IsWhiteSpace(content[valueStart])) valueStart++;
            int valueEnd = valueStart;
            while (valueEnd < content.Length && char.IsDigit(content[valueEnd])) valueEnd++;
            if (valueEnd > valueStart) {
                int id = 0;
                for (int index = valueStart; index < valueEnd; index++) id = checked(id * 10 + content[index] - '0');
                if (!ids.Contains(id)) ids.Add(id);
            }

            searchIndex = valueEnd > searchIndex ? valueEnd : searchIndex + marker.Length;
        }

        ids.Sort();
        return ids;
    }

    private static List<(string Name, int Id)> FilterPdfResources(
        string content,
        List<(string Name, int Id)> resources) =>
        string.IsNullOrEmpty(content) || resources.Count == 0
            ? new List<(string Name, int Id)>()
            : FilterPdfResources(CollectPdfResourceNames(content), resources);

    private static List<(string Name, int Id)> FilterPdfResources(
        byte[] content,
        List<(string Name, int Id)> resources) =>
        content.Length == 0 || resources.Count == 0
            ? new List<(string Name, int Id)>()
            : FilterPdfResources(CollectPdfResourceNames(content, content.Length), resources);

    private static List<(string Name, int Id)> FilterPdfResources(
        HashSet<string> usedNames,
        List<(string Name, int Id)> resources) {
        var used = new List<(string Name, int Id)>();
        if (usedNames.Count == 0) return used;
#if NET9_0_OR_GREATER
        HashSet<string>.AlternateLookup<ReadOnlySpan<char>> lookup = usedNames.GetAlternateLookup<ReadOnlySpan<char>>();
#endif
        for (int index = 0; index < resources.Count; index++) {
#if NET9_0_OR_GREATER
            if (lookup.Contains(resources[index].Name.AsSpan().TrimStart('/'))) used.Add(resources[index]);
#else
            if (usedNames.Contains(resources[index].Name.TrimStart('/'))) used.Add(resources[index]);
#endif
        }
        return used;
    }

    // Every resource name the content uses: a name runs from '/' to the next '/' or whitespace and counts when
    // whitespace or the end follows it. Collected once so a page's resource checks do not each rescan it.
    private static HashSet<string> CollectPdfResourceNames(byte[] content, int contentLength) {
        var names = new HashSet<string>(StringComparer.Ordinal);
#if NET9_0_OR_GREATER
        // Content repeats a few names many times; only a name not seen yet becomes a string.
        HashSet<string>.AlternateLookup<ReadOnlySpan<char>> lookup = names.GetAlternateLookup<ReadOnlySpan<char>>();
        Span<char> buffer = stackalloc char[128];
#endif
        for (int index = 0; index < contentLength; index++) {
            index = Array.IndexOf(content, (byte)'/', index, contentLength - index);
            if (index < 0) break;
            int end = index + 1;
            while (end < contentLength && content[end] != (byte)'/' && !char.IsWhiteSpace((char)content[end])) end++;
            if (end == contentLength || char.IsWhiteSpace((char)content[end])) {
                int length = end - index - 1;
#if NET9_0_OR_GREATER
                if (length <= buffer.Length) {
                    Span<char> name = buffer.Slice(0, length);
                    int decoded = System.Text.Encoding.ASCII.GetChars(content.AsSpan(index + 1, length), name);
                    if (decoded == length && lookup.Contains(name)) {
                        index = end - 1;
                        continue;
                    }
                }
#endif
                names.Add(System.Text.Encoding.ASCII.GetString(content, index + 1, length));
            }
            index = end - 1;
        }
        return names;
    }

    /// <summary>The same names from content that is still text.</summary>
    private static HashSet<string> CollectPdfResourceNames(string content) {
        var names = new HashSet<string>(StringComparer.Ordinal);
#if NET9_0_OR_GREATER
        HashSet<string>.AlternateLookup<ReadOnlySpan<char>> lookup = names.GetAlternateLookup<ReadOnlySpan<char>>();
#endif
        for (int index = content.IndexOf('/'); index >= 0 && index < content.Length; index = content.IndexOf('/', index)) {
            int start = index + 1;
            int end = start;
            while (end < content.Length && content[end] != '/' && !char.IsWhiteSpace(content[end])) end++;
            if (end == content.Length || char.IsWhiteSpace(content[end])) {
#if NET9_0_OR_GREATER
                lookup.Add(content.AsSpan(start, end - start));
#else
                names.Add(content.Substring(start, end - start));
#endif
            }
            index = end;
        }
        return names;
    }

    // True when every byte is ASCII (< 0x80). Only then does the stored content (Latin1-encoded) round-trip
    // to the same bytes as Encoding.ASCII.GetBytes(decoded content), which the plain-page fast path relies on.
    // Empty, or ASCII ending in white space: such a prefix keeps its resource names apart from what follows.
    private static bool IsAsciiPrefix(string content) {
        if (content.Length == 0) return true;
        return char.IsWhiteSpace(content[content.Length - 1]) && IsAsciiText(content);
    }

    private static bool IsAsciiText(string content) {
        foreach (char character in content) {
            if (character >= 0x80) return false;
        }
        return true;
    }

    private static bool IsAsciiContent(byte[] content, int contentLength) {
        for (int i = 0; i < contentLength; i++) {
            if (content[i] >= 0x80) {
                return false;
            }
        }

        return true;
    }

    // Generated content streams and PDF resource names are ASCII, so scan the stored bytes directly.
    private static bool UsesPdfResource(byte[] content, int contentLength, string name) {
        int nameLength = name.Length;
        if (nameLength == 0) return true;
        int limit = contentLength - nameLength;
        for (int index = 0; index <= limit; index++) {
            index = Array.IndexOf(content, (byte)name[0], index, limit - index + 1);
            if (index < 0) return false;
            int j = 1;
            while (j < nameLength && content[index + j] == (byte)name[j]) {
                j++;
            }

            if (j == nameLength) {
                int next = index + nameLength;
                if (next >= contentLength || char.IsWhiteSpace((char)content[next])) {
                    return true;
                }

                index = next - 1;
            }
        }

        return false;
    }

    private static string BuildPageBackground(LayoutResult.Page page, PdfCreateOptions options, string pageBackgroundShapeContent, string? watermarkText, string? textWatermarkGraphicsStateName, PdfPageBorder? pageBorder, string? pageBorderGraphicsStateName, bool markDecorativeArtifacts, string? textWatermarkXObject) {
        var sb = new StringBuilder();
        if (options.BackgroundColor.HasValue) {
            var backgroundColor = new StringBuilder();
            new ContentStreamBuilder(backgroundColor)
                .SaveState()
                .FillColor(options.BackgroundColor.Value)
                .Rectangle(0, 0, options.PageWidth.ToPoints(), options.PageHeight.ToPoints())
                .FillPath()
                .RestoreState();
            sb.Append(WrapArtifactContent(backgroundColor.ToString(), markDecorativeArtifacts));
        }

        sb.Append(WrapArtifactContent(pageBackgroundShapeContent, markDecorativeArtifacts));

        foreach (PageImage image in page.Images) {
            if (image.IsBackgroundDecoration) {
                AppendPageImageDraw(sb, image);
            }
        }

        if (textWatermarkXObject != null) {
            var watermarkContent = new StringBuilder();
            var content = new ContentStreamBuilder(watermarkContent).SaveState();
            if (!string.IsNullOrEmpty(textWatermarkGraphicsStateName)) content.GraphicsState(textWatermarkGraphicsStateName!);
            content.XObject(textWatermarkXObject).RestoreState();
            sb.Append(WrapArtifactContent(watermarkContent.ToString(), markDecorativeArtifacts));
        } else if (watermarkText != null) {
            sb.Append(WrapArtifactContent(watermarkText, markDecorativeArtifacts));
        }

        if (pageBorder != null && pageBorder.Opacity > 0D) {
            var pageBorderContent = new StringBuilder();
            AppendPageBorder(pageBorderContent, options, pageBorder, pageBorderGraphicsStateName);
            sb.Append(WrapArtifactContent(pageBorderContent.ToString(), markDecorativeArtifacts));
        }

        return sb.ToString();
    }

    private static string WrapArtifactContent(string content, bool enabled, string properties = "/Type /Layout") {
        if (!enabled || string.IsNullOrEmpty(content)) {
            return content;
        }

        return "/Artifact << " + properties + " >> BDC\n" + content + "EMC\n";
    }

    private static void AssignFigureMarkedContentIds(LayoutResult.Page page) {
        foreach (PageImage image in page.Images) {
            if (image.SuppressAccessibilityWrapper || image.IsBackgroundDecoration || string.IsNullOrWhiteSpace(image.AlternativeText) || image.MarkedContentId.HasValue || image.StructElementIndex.HasValue) {
                continue;
            }

            int markedContentId = page.NextMarkedContentId++;
            int structElementIndex = page.StructElements.Count;
            image.MarkedContentId = markedContentId;
            image.StructElementIndex = structElementIndex;
            PageStructElement element = image.NavigationTarget ?? new PageStructElement();
            element.MarkedContentId = markedContentId;
            element.StructureType = "Figure";
            element.AlternativeText = image.AlternativeText!;
            element.ParentElementIndex = image.StructureParentElementIndex;
            element.ParentElement = image.StructureParentElement;
            element.LogicalOrder = image.LogicalOrder;
            page.StructElements.Add(element);
        }
    }

    private static void AttachAnnotationToStructElement(PageStructElement structElement, int annotationObjectId, int annotationStructParentIndex) {
        if (!structElement.AnnotationObjectId.HasValue) {
            structElement.AnnotationObjectId = annotationObjectId;
            structElement.AnnotationStructParentIndex = annotationStructParentIndex;
            return;
        }

        (structElement.AdditionalAnnotationObjectIds ??= new System.Collections.Generic.List<int>()).Add(annotationObjectId);
        (structElement.AdditionalAnnotationStructParentIndexes ??= new System.Collections.Generic.List<int>()).Add(annotationStructParentIndex);
    }

    private static void AssignStructParentIndex(LayoutResult.Page page, ref int nextStructParentIndex) {
        bool hasPageMarkedContent = page.StructElements.Any(element =>
            element.MarkedContentId.HasValue && FindMarkedContentStreamObjectId(page, element.MarkedContentId.Value) == null ||
            element.AdditionalMarkedContentIds != null && element.AdditionalMarkedContentIds.Any(id => FindMarkedContentStreamObjectId(page, id) == null));
        if (hasPageMarkedContent && !page.StructParentIndex.HasValue) {
            page.StructParentIndex = nextStructParentIndex++;
        }
    }

    private static AnnotationStructureReference? RegisterAnnotationStructureReference(LayoutResult.Page page, bool markInfo, ref int nextStructParentIndex, string structureType, int? parentElementIndex = null, PageStructElement? parentElement = null, long? logicalOrder = null, PageStructElement? reservedElement = null) {
        if (!markInfo) {
            return null;
        }

        var reference = new AnnotationStructureReference {
            StructParentIndex = nextStructParentIndex++,
            StructElementIndex = page.StructElements.Count
        };
        PageStructElement element = reservedElement ?? new PageStructElement();
        element.StructureType = structureType;
        element.AnnotationStructParentIndex = reference.StructParentIndex;
        element.ParentElementIndex = parentElementIndex;
        element.ParentElement = parentElement;
        element.LogicalOrder = logicalOrder;
        page.StructElements.Add(element);
        return reference;
    }

    private static void CompleteAnnotationStructureReference(LayoutResult.Page page, AnnotationStructureReference? reference, int annotationObjectId) {
        if (reference == null) {
            return;
        }

        reference.ObjectId = annotationObjectId;
        if (reference.StructElementIndex >= 0 && reference.StructElementIndex < page.StructElements.Count) {
            page.StructElements[reference.StructElementIndex].AnnotationObjectId = annotationObjectId;
        }
    }

    private static int? FindMarkedContentStreamObjectId(LayoutResult.Page page, int markedContentId) {
        for (int index = 0; index < page.EffectGroups.Count; index++) {
            PageEffectGroup effect = page.EffectGroups[index];
            if (effect.MarkedContentIds.Contains(markedContentId)) return effect.ObjectId;
        }

        return null;
    }

    private static List<int?> BuildMarkedContentParentArray(List<(int MarkedContentId, int ObjectId)> mappings) {
        if (mappings.Count == 0) return new List<int?>();
        int maximumId = mappings.Max(mapping => mapping.MarkedContentId);
        var result = Enumerable.Repeat<int?>(null, maximumId + 1).ToList();
        for (int index = 0; index < mappings.Count; index++) {
            result[mappings[index].MarkedContentId] = mappings[index].ObjectId;
        }

        return result;
    }

    private static string BuildPageBackgroundShapes(LayoutResult.Page page, System.Collections.Generic.IReadOnlyList<PdfPageBackgroundShape> shapes, bool isFirstPage) {
        if (shapes.Count == 0) {
            return string.Empty;
        }

        var sb = new StringBuilder();
        foreach (PdfPageBackgroundShape backgroundShape in shapes) {
            if (backgroundShape.FirstPageOnly && !isFirstPage) continue;
            OfficeIMO.Drawing.OfficeShape shape = backgroundShape.Shape;
            DrawHeaderFooterShapeGeometryAt(sb, page, shape, backgroundShape.X.ToPoints(), backgroundShape.Y.ToPoints());
        }

        return sb.ToString();
    }

    private static void AppendPageBorder(StringBuilder sb, PdfCreateOptions options, PdfPageBorder border, string? graphicsStateName) {
        if (border.Frame is { } frame) {
            AppendPageBorderFrame(sb, options, frame);
            return;
        }

        double inset = border.Inset.ToPoints();
        double pathX = inset;
        double pathY = inset;
        double pathWidth = options.PageWidth.ToPoints() - (inset * 2D);
        double pathHeight = options.PageHeight.ToPoints() - (inset * 2D);
        if (pathWidth <= 0D || pathHeight <= 0D || double.IsNaN(pathWidth) || double.IsInfinity(pathWidth) || double.IsNaN(pathHeight) || double.IsInfinity(pathHeight)) {
            throw new ArgumentException("PDF page border inset must leave a positive border rectangle.");
        }

        var content = new ContentStreamBuilder(sb)
            .SaveState();
        if (!string.IsNullOrEmpty(graphicsStateName)) {
            content.GraphicsState(graphicsStateName!);
        }

        content
            .StrokeColor(border.Color)
            .LineWidth(border.Width.ToPoints());
        ApplyStrokeStyle(content, border.DashStyle, border.Width.ToPoints(), strokeLineCap: null, strokeLineJoin: null);
        content
            .Rectangle(pathX, pathY, pathWidth, pathHeight)
            .StrokePath()
            .RestoreState();
    }

    private static void AddPageBackgroundImage(LayoutResult.Page page, PdfCreateOptions options, PdfPageBackgroundImage image) {
        double imageWidth = image.ImageInfo.Width > 0 ? image.ImageInfo.Width : options.PageWidth.ToPoints();
        double imageHeight = image.ImageInfo.Height > 0 ? image.ImageInfo.Height : options.PageHeight.ToPoints();
        OfficeImageRenderPlan renderPlan = OfficeImageRenderPlan.CreateBottomLeft(
            imageWidth,
            imageHeight,
            0D,
            0D,
            options.PageWidth.ToPoints(),
            options.PageHeight.ToPoints(),
            image.Fit);
        bool flatten = options.WritesOpaqueArtwork && image.ImageInfo.Format != OfficeImageFormat.Svg;
        string? stateName = image.Opacity < 1D && !flatten
            ? EnsureHeaderFooterGraphicsState(page, image.Opacity, image.Opacity)
            : null;

        page.Images.Add(new PageImage {
            Data = image.DataSnapshot,
            Info = image.ImageInfo,
            PreparedStream = image.PreparedStream,
            X = renderPlan.ImagePlacement.X,
            Y = renderPlan.ImagePlacement.Y,
            W = renderPlan.ImagePlacement.Width,
            H = renderPlan.ImagePlacement.Height,
            IsBackgroundDecoration = true,
            Opacity = image.Opacity,
            FlattenedOpacity = flatten ? image.Opacity : 1D,
            GraphicsStateName = stateName
        });
    }

    private static void AddImageWatermark(LayoutResult.Page page, PdfCreateOptions options, PdfImageWatermark watermark) {
        double x = (options.PageWidth.ToPoints() - watermark.Width.ToPoints()) / 2D;
        double y = (options.PageHeight.ToPoints() - watermark.Height.ToPoints()) / 2D;
        if (watermark.CenteredBetweenMargins.Across) x += (options.MarginLeft.ToPoints() - options.MarginRight.ToPoints()) / 2D;
        if (watermark.CenteredBetweenMargins.Down) y += (options.MarginBottom.ToPoints() - options.MarginTop.ToPoints()) / 2D;
        bool flatten = options.WritesOpaqueArtwork && watermark.ImageInfo.Format != OfficeImageFormat.Svg;
        string? stateName = watermark.Opacity < 1D && !flatten
            ? EnsureHeaderFooterGraphicsState(page, watermark.Opacity, watermark.Opacity)
            : null;

        page.Images.Add(new PageImage {
            Data = watermark.DataSnapshot,
            Info = watermark.ImageInfo,
            PreparedStream = watermark.PreparedStream,
            X = x,
            Y = y,
            W = watermark.Width.ToPoints(),
            H = watermark.Height.ToPoints(),
            IsBackgroundDecoration = true,
            Opacity = watermark.Opacity,
            FlattenedOpacity = flatten ? watermark.Opacity : 1D,
            RotationAngle = watermark.RotationAngle,
            GraphicsStateName = stateName
        });
    }

    private static List<PageNumberInfo> BuildPageNumberInfos(IReadOnlyList<LayoutResult.Page> pages) {
        var seen = new Dictionary<int, int>();
        var sectionPages = new Dictionary<int, int>();
        foreach (var page in pages) {
            if (page.RunningContentSections == null) continue;
            foreach (int sectionId in page.RunningContentSections) {
                sectionPages.TryGetValue(sectionId, out int count);
                sectionPages[sectionId] = count + 1;
            }
        }
        var pending = new List<(int VariantPageNumber, int PageNumber, int SequenceId, int GroupId)>(pages.Count);
        int nextSequenceId = 0;
        int currentSequenceId = -1;
        int currentVisiblePageNumber = 0;
        var logicalPageNumbers = new Dictionary<int, int>();

        foreach (var page in pages) {
            seen.TryGetValue(page.PageGroupId, out int pageNumber);
            pageNumber++;
            seen[page.PageGroupId] = pageNumber;

            bool firstPageOfGroup = pageNumber == 1;
            if (pending.Count == 0 || (firstPageOfGroup && page.Options.HasExplicitPageNumberStart)) {
                currentSequenceId = nextSequenceId++;
            }
            currentVisiblePageNumber = ResolveNextVisiblePageNumber(pending.Count, firstPageOfGroup,
                currentVisiblePageNumber, page.Options);

            // A continuous source section can share its first page with the
            // preceding section. Count that page in both sections, while the
            // running variants belong to the section whose body owns the page.
            if (page.RunningContentSections != null)
                foreach (int sectionId in page.RunningContentSections) {
                    logicalPageNumbers.TryGetValue(sectionId, out int logicalPage);
                    logicalPageNumbers[sectionId] = logicalPage + 1;
                }
            int variantPage = page.RunningContentSectionId is int owner && logicalPageNumbers.TryGetValue(owner, out int ownerPage)
                ? ownerPage : pageNumber;
            pending.Add((variantPage, currentVisiblePageNumber, currentSequenceId, page.PageGroupId));
            // A group that begins part way down this page counts it as its first page; a
            // restart therefore numbers the following page with the start value plus one.
            if (page.ContinuedPageGroups != null) {
                foreach (var continued in page.ContinuedPageGroups) {
                    seen.TryGetValue(continued.GroupId, out int continuedPages);
                    seen[continued.GroupId] = continuedPages + 1;
                    if (continued.Options.HasExplicitPageNumberStart) {
                        currentSequenceId = nextSequenceId++;
                        currentVisiblePageNumber = continued.Options.PageNumberStart;
                    }
                }
            }
        }

        var totals = new Dictionary<int, int>();
        foreach (var item in pending) {
            totals[item.SequenceId] = item.PageNumber;
        }

        var infos = new List<PageNumberInfo>(pages.Count);
        for (int index = 0; index < pending.Count; index++) {
            var item = pending[index];
            int count = pages[index].RunningContentSectionId is int sectionId && sectionPages.TryGetValue(sectionId, out int logicalCount)
                ? logicalCount : seen[item.GroupId];
            infos.Add(new PageNumberInfo(item.VariantPageNumber, item.PageNumber, totals[item.SequenceId], count));
        }

        return infos;
    }

    private static void ValidateNamedDestinationLinks(IReadOnlyList<LayoutResult.Page> pages, Action<int, string>? missingDestination,
        Func<string, string?>? resolveMissingDestination, PdfPageMarkNavigation? navigation, CancellationToken cancellationToken) {
        var destinations = new HashSet<string>(StringComparer.Ordinal);
        foreach (var page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var destination in page.NamedDestinations) {
                if (string.IsNullOrWhiteSpace(destination.Name)) {
                    continue;
                }

                if (!destinations.Add(destination.Name)) {
                    throw new ArgumentException("PDF bookmark names must be unique.");
                }
            }
        }

        if (missingDestination == null) {
            var missingMarks = new HashSet<string>(StringComparer.Ordinal);
            foreach (var page in pages) {
                cancellationToken.ThrowIfCancellationRequested();
                // The text of a page mark can turn out to be on no page.
                if (navigation != null) page.Annotations.RemoveAll(annotation => {
                    if (annotation.DestinationName is not { } name || destinations.Contains(name) || !navigation.HasDestination(name)) return false;
                    if (missingMarks.Add(name)) navigation.MissingDestination?.Invoke(name);
                    return true;
                });
                foreach (var annotation in page.Annotations) {
                    string? name = annotation.DestinationName;
                    if (!string.IsNullOrWhiteSpace(name) && !destinations.Contains(name!))
                        throw new ArgumentException($"PDF bookmark link target '{name}' was not found.");
                }
            }
            return;
        }

        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int page = index;
            pages[index].Annotations.RemoveAll(annotation => {
                string? name = annotation.DestinationName;
                if (string.IsNullOrWhiteSpace(name) || destinations.Contains(name!)) return false;
                string? replacement = resolveMissingDestination?.Invoke(name!);
                if (replacement != null && destinations.Contains(replacement)) {
                    annotation.DestinationName = replacement;
                    return false;
                }
                missingDestination(page, name!);
                return true;
            });
        }
    }

    private static void ValidateGeneratedFormFieldNames(IReadOnlyList<LayoutResult.Page> pages) {
        var names = new Dictionary<string, FormFieldAnnotation>(StringComparer.Ordinal);
        foreach (var page in pages) {
            foreach (var field in page.FormFields) {
                if (!names.TryGetValue(field.Name, out FormFieldAnnotation? existing)) {
                    names[field.Name] = field;
                    continue;
                }
                bool positionedRadioContinuation = existing.Kind == FormFieldAnnotationKind.RadioButtonGroup
                    && field.Kind == FormFieldAnnotationKind.RadioButtonGroup
                    && existing.RadioWidgets.Count > 0
                    && field.RadioWidgets.Count > 0;
                if (!positionedRadioContinuation && !IsInlineFormContinuation(existing, field)) {
                    throw new ArgumentException("PDF generated form field names must be unique: " + field.Name);
                }
            }
        }
    }

    private static int BuildOutlines(IList<byte[]> objects, IReadOnlyList<LayoutResult.Page> pages, List<int> pageIds, int outlineExpansionLevel, bool structuredDestinations = false, bool requireStructureDestinations = false) {
        var root = new OutlineNode { Level = 0 };
        var stack = new Stack<OutlineNode>();
        stack.Push(root);

        var bookmarkEntries = new List<(PageBookmark Bookmark, int PageIndex, int EncounterOrder)>();
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            foreach (var bookmark in pages[pageIndex].Bookmarks) {
                bookmarkEntries.Add((bookmark, pageIndex, bookmarkEntries.Count));
            }
        }

        if (bookmarkEntries.Count > 0 && bookmarkEntries.All(static entry => entry.Bookmark.DocumentOrder.HasValue)) {
            bookmarkEntries.Sort(static (left, right) => {
                int order = left.Bookmark.DocumentOrder!.Value.CompareTo(right.Bookmark.DocumentOrder!.Value);
                return order != 0 ? order : left.EncounterOrder.CompareTo(right.EncounterOrder);
            });
        }

        foreach ((PageBookmark bookmark, int pageIndex, _) in bookmarkEntries) {
            if (string.IsNullOrWhiteSpace(bookmark.Title)) {
                continue;
            }

            int level = Math.Max(1, bookmark.Level);
            while (stack.Count > 1 && stack.Peek().Level >= level) {
                stack.Pop();
            }

            var parent = stack.Peek();
            var node = new OutlineNode {
                Level = level,
                PageIndex = pageIndex,
                Title = bookmark.Title,
                Y = bookmark.Y, X = bookmark.X, Uri = bookmark.Uri,
                OutlineState = bookmark.OutlineState,
                StructureElement = bookmark.StructureElement, StructureElementKey = bookmark.StructureElementKey,
                Parent = parent, SiblingIndex = parent.Children.Count
            };
            parent.Children.Add(node);
            stack.Push(node);
        }

        if (root.Children.Count == 0) {
            return 0;
        }

        int rootId = ReserveObject(objects);
        foreach (var node in EnumerateOutlines(root.Children)) {
            node.Id = ReserveObject(objects);
        }

        foreach (var node in EnumerateOutlines(root.Children)) {
            int parentId = node.Parent == null || node.Parent == root ? rootId : node.Parent.Id;
            int index = node.SiblingIndex;
            int previousId = index > 0 && node.Parent != null ? node.Parent.Children[index - 1].Id : 0;
            int nextId = node.Parent != null && index >= 0 && index < node.Parent.Children.Count - 1 ? node.Parent.Children[index + 1].Id : 0;
            int firstChildId = node.Children.Count > 0 ? node.Children[0].Id : 0;
            int lastChildId = node.Children.Count > 0 ? node.Children[node.Children.Count - 1].Id : 0;
            int descendantCount = IsOutlineExpanded(node, outlineExpansionLevel)
                ? CountVisibleOutlines(node.Children, outlineExpansionLevel)
                : -CountOutlines(node.Children);
            int pageId = pageIds[node.PageIndex];

            ReplaceObject(objects, node.Id, PdfOutlineDictionaryBuilder.BuildOutlineItem(
                node.Title,
                parentId,
                previousId,
                nextId,
                firstChildId,
                lastChildId,
                descendantCount,
                pageId,
                node.Y, node.X, node.Uri,
                structuredDestinations && node.Uri == null
                    ? ResolveOutlineStructureId(pages[node.PageIndex], node, requireStructureDestinations) : null));
        }

        ReplaceObject(objects, rootId, PdfOutlineDictionaryBuilder.BuildOutlineRoot(
            root.Children[0].Id,
            root.Children[root.Children.Count - 1].Id,
            CountVisibleOutlines(root.Children, outlineExpansionLevel)));

        return rootId;
    }



    private static IEnumerable<OutlineNode> EnumerateOutlines(IEnumerable<OutlineNode> nodes) {
        foreach (var node in nodes) {
            yield return node;
            foreach (var child in EnumerateOutlines(node.Children)) {
                yield return child;
            }
        }
    }

    private static int CountOutlines(IEnumerable<OutlineNode> nodes) {
        int count = 0;
        foreach (var node in nodes) {
            count++;
            count += CountOutlines(node.Children);
        }

        return count;
    }

    private static int CountVisibleOutlines(IEnumerable<OutlineNode> nodes, int outlineExpansionLevel) {
        int count = 0;
        foreach (var node in nodes) {
            count++;
            if (IsOutlineExpanded(node, outlineExpansionLevel)) {
                count += CountVisibleOutlines(node.Children, outlineExpansionLevel);
            }
        }

        return count;
    }

    private static bool IsOutlineExpanded(OutlineNode node, int outlineExpansionLevel) =>
        node.Children.Count > 0
        && (node.OutlineState == PdfOutlineState.Open
            || node.OutlineState == PdfOutlineState.Default && node.Level <= outlineExpansionLevel);

}

internal static partial class PdfWriter {
    // Native documents and section presentations resolve their default fonts before layout measures text.
    private static LayoutResult LayoutCheckedBlocks(PdfDocument doc, IEnumerable<IPdfBlock> blocks, PdfCreateOptions opts,
        System.Threading.CancellationToken cancellationToken) {
        try {
            return LayoutBlocks(blocks, opts, cancellationToken);
        } catch (PdfDocument.DeferredTextCheckException) {
            doc.CheckTextWithDeferredCanvases(cancellationToken);
            ApplyDefaultFontEmbedding(blocks, opts);
            opts.ResetEmbeddedFontProgramUsage();
            return LayoutBlocks(blocks, opts, cancellationToken);
        }
    }

    internal static void ApplyDefaultFontEmbedding(IEnumerable<IPdfBlock> blocks, PdfCreateOptions opts) {
        opts.ApplyDefaultFontEmbedding();
        foreach (IPdfBlock block in blocks) {
            if (block is PageBlock page) page.Options.ApplyDefaultFontEmbedding();
            else if (block is RunningContentSectionBlock section) section.ContinuationOptions?.ApplyDefaultFontEmbedding();
        }
    }
}
