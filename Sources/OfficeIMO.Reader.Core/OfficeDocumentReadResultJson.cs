using System.Text.Json;
using System.Text.Json.Serialization;

namespace OfficeIMO.Reader;

/// <summary>
/// Writes the shared OfficeIMO document read result envelope as JSON. Read it back with
/// <see cref="OfficeDocumentReadResult.Parse(string)"/>.
/// </summary>
public static partial class OfficeDocumentReadResultJson {
    private static readonly string[] RequiredTopLevelProperties = {
        "schemaId",
        "schemaVersion",
        "kind",
        "source",
        "capabilitiesUsed",
        "chunks",
        "metadata",
        "pages",
        "blocks",
        "tables",
        "assets",
        "links",
        "forms",
        "ocrCandidates",
        "visuals",
        "diagnostics"
    };

    private static readonly HashSet<string> AllowedTopLevelProperties = new HashSet<string>(
        new[] {
            "schemaId",
            "schemaVersion",
            "kind",
            "source",
            "capabilitiesUsed",
            "markdown",
            "html",
            "json",
            "chunks",
            "metadata",
            "pages",
            "blocks",
            "tables",
            "assets",
            "links",
            "forms",
            "ocrCandidates",
            "visuals",
            "diagnostics",
            "nestedDocuments"
        },
        StringComparer.Ordinal);

    /// <summary>
    /// Serializes a document read result into the stable OfficeIMO transport shape.
    /// </summary>
    /// <param name="result">Read result to serialize.</param>
    /// <param name="indented">When true, writes indented JSON for diagnostics and fixtures.</param>
    internal static string Serialize(OfficeDocumentReadResult result, bool indented = false) {
        ArgumentNullException.ThrowIfNull(result);
        string schemaId = string.IsNullOrWhiteSpace(result.SchemaId)
            ? OfficeDocumentReadResultSchema.Id
            : result.SchemaId;
        int schemaVersion = result.SchemaVersion == 0
            ? OfficeDocumentReadResultSchema.CurrentVersion
            : result.SchemaVersion;
        OfficeDocumentReadResultSchema.EnsureSupported(schemaId, schemaVersion);
        EnsureKindSupported(schemaVersion, result.Kind);
        EnsureChunkKindsSupported(schemaVersion, result.Chunks);
        EnsureStringCollection(result.CapabilitiesUsed, "capabilitiesUsed");
        EnsureDiagnosticContracts(result.Diagnostics);

        EnsureAcyclicNestedResults(result, new HashSet<OfficeDocumentReadResult>(), 0);
        return JsonSerializer.Serialize(NormalizeForSerialization(result, schemaId, schemaVersion),
            ReaderJsonSerializerContext.GetTypeInfo<OfficeDocumentReadResult>(CreateOptions(indented, propertyNameCaseInsensitive: false)));
    }

    /// <summary>
    /// Serializes a document read result into the stable OfficeIMO transport shape.
    /// </summary>
    /// <param name="result">Read result to serialize.</param>
    /// <param name="indented">When true, writes indented JSON for diagnostics and fixtures.</param>
    public static string ToJson(this OfficeDocumentReadResult result, bool indented = false) {
        return Serialize(result, indented);
    }

    /// <summary>
    /// Deserializes a current, supported document read result transport payload.
    /// </summary>
    /// <param name="json">UTF-16 JSON text containing one complete result envelope.</param>
    /// <exception cref="JsonException">The payload is not valid JSON or cannot be mapped to the transport model.</exception>
    /// <exception cref="OfficeDocumentReadResultSchemaException">The schema identifier or version is not supported.</exception>
    internal static OfficeDocumentReadResult Deserialize(string json) {
        ArgumentNullException.ThrowIfNull(json);

        using JsonDocument document = JsonDocument.Parse(json);
        JsonElement root = document.RootElement;
        if (root.ValueKind != JsonValueKind.Object) {
            throw new JsonException("The document read result payload must be a JSON object.");
        }

        string? schemaId = TryReadSchemaId(root);
        int schemaVersion = TryReadSchemaVersion(root);
        OfficeDocumentReadResultSchema.EnsureSupported(schemaId, schemaVersion);
        ValidateTransportEnvelope(root);

        OfficeDocumentReadResult? result = JsonSerializer.Deserialize(json,
            ReaderJsonSerializerContext.GetTypeInfo<OfficeDocumentReadResult>(CreateOptions(indented: false, propertyNameCaseInsensitive: true)));
        if (result == null) {
            throw new JsonException("The document read result payload produced a null result.");
        }
        EnsureKindSupported(schemaVersion, result.Kind);
        EnsureChunkKindsSupported(schemaVersion, result.Chunks);
        EnsureNestedDeserializedContracts(result);
        result = NormalizeDeserializedResult(result);
        EnsureDiagnosticContracts(result.Diagnostics);
        return result;
    }

    private static JsonSerializerOptions CreateOptions(bool indented, bool propertyNameCaseInsensitive) {
        return new JsonSerializerOptions {
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
            PropertyNameCaseInsensitive = propertyNameCaseInsensitive,
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            WriteIndented = indented,
            Converters = { ReaderJsonNumberConverter.Instance }
        };
    }

    private static OfficeDocumentReadResult NormalizeForSerialization(
        OfficeDocumentReadResult result,
        string schemaId,
        int schemaVersion) {
        return new OfficeDocumentReadResult {
            SchemaId = schemaId,
            SchemaVersion = schemaVersion,
            Kind = result.Kind,
            Source = result.Source ?? new OfficeDocumentSource(),
            CapabilitiesUsed = result.CapabilitiesUsed ?? Array.Empty<string>(),
            Markdown = result.Markdown,
            Html = result.Html,
            Json = result.Json,
            Chunks = result.Chunks ?? Array.Empty<ReaderChunk>(),
            Metadata = NormalizeMetadata(result.Metadata),
            Pages = result.Pages ?? Array.Empty<OfficeDocumentPage>(),
            Blocks = result.Blocks ?? Array.Empty<OfficeDocumentBlock>(),
            Tables = result.Tables ?? Array.Empty<ReaderTable>(),
            Assets = result.Assets ?? Array.Empty<OfficeDocumentAsset>(),
            Links = result.Links ?? Array.Empty<OfficeDocumentLink>(),
            Forms = result.Forms ?? Array.Empty<OfficeDocumentFormField>(),
            OcrCandidates = result.OcrCandidates ?? Array.Empty<OfficeDocumentOcrCandidate>(),
            Visuals = result.Visuals ?? Array.Empty<ReaderVisual>(),
            Diagnostics = NormalizeDiagnostics(result.Diagnostics),
            NestedDocuments = NormalizeNestedForSerialization(result, schemaVersion)
        };
    }

    private static IReadOnlyList<OfficeDocumentMetadataEntry> NormalizeMetadata(
        IReadOnlyList<OfficeDocumentMetadataEntry>? metadata) {
        if (metadata == null || metadata.Count == 0) return Array.Empty<OfficeDocumentMetadataEntry>();

        var normalized = new OfficeDocumentMetadataEntry[metadata.Count];
        for (int index = 0; index < metadata.Count; index++) {
            OfficeDocumentMetadataEntry? entry = metadata[index];
            if (entry == null) {
                normalized[index] = null!;
                continue;
            }

            normalized[index] = new OfficeDocumentMetadataEntry {
                Id = entry.Id,
                Category = entry.Category,
                Name = entry.Name,
                Value = entry.Value,
                ValueType = entry.ValueType,
                SourceObjectId = entry.SourceObjectId,
                Location = entry.Location,
                Attributes = SortAttributes(entry.Attributes)
            };
        }
        return normalized;
    }

    private static IReadOnlyList<OfficeDocumentDiagnostic> NormalizeDiagnostics(
        IReadOnlyList<OfficeDocumentDiagnostic>? diagnostics) {
        if (diagnostics == null || diagnostics.Count == 0) return Array.Empty<OfficeDocumentDiagnostic>();

        var normalized = new OfficeDocumentDiagnostic[diagnostics.Count];
        for (int index = 0; index < diagnostics.Count; index++) {
            OfficeDocumentDiagnostic? diagnostic = diagnostics[index];
            if (diagnostic == null) {
                normalized[index] = null!;
                continue;
            }

            normalized[index] = new OfficeDocumentDiagnostic {
                Severity = diagnostic.Severity,
                Category = diagnostic.Category,
                Code = diagnostic.Code,
                Message = diagnostic.Message,
                Source = diagnostic.Source,
                IsRecoverable = diagnostic.IsRecoverable,
                Location = diagnostic.Location,
                Attributes = SortAttributes(diagnostic.Attributes)
            };
        }
        return normalized;
    }

    private static IReadOnlyDictionary<string, string> SortAttributes(
        IReadOnlyDictionary<string, string>? attributes) {
        var sorted = new SortedDictionary<string, string>(StringComparer.Ordinal);
        if (attributes == null) return sorted;

        foreach (KeyValuePair<string, string> attribute in attributes) {
            sorted[attribute.Key] = attribute.Value;
        }
        return sorted;
    }

    private static void EnsureRequiredTopLevelProperties(JsonElement root) {
        for (int index = 0; index < RequiredTopLevelProperties.Length; index++) {
            string propertyName = RequiredTopLevelProperties[index];
            if (!root.TryGetProperty(propertyName, out JsonElement property)) {
                throw new JsonException($"Required document read result property '{propertyName}' is missing.");
            }
            if (property.ValueKind == JsonValueKind.Null) {
                throw new JsonException($"Required document read result property '{propertyName}' cannot be null.");
            }
        }
    }

    private static void EnsureKnownTopLevelProperties(JsonElement root) {
        foreach (JsonProperty property in root.EnumerateObject()) {
            if (!AllowedTopLevelProperties.Contains(property.Name)) {
                throw new JsonException($"Unknown document read result property '{property.Name}'.");
            }
        }
    }

    private static void EnsureDiagnosticContracts(IReadOnlyList<OfficeDocumentDiagnostic>? diagnostics) {
        if (diagnostics == null) return;

        for (int index = 0; index < diagnostics.Count; index++) {
            OfficeDocumentDiagnostic? diagnostic = diagnostics[index];
            if (diagnostic == null || string.IsNullOrWhiteSpace(diagnostic.Code)) {
                throw new JsonException($"Document diagnostic at index {index} must have a non-empty code.");
            }
            if (diagnostic.Message == null) {
                throw new JsonException($"Document diagnostic at index {index} must have a message string.");
            }
            if (diagnostic.Attributes == null) {
                throw new JsonException($"Document diagnostic at index {index} must have an attributes object.");
            }
            foreach (KeyValuePair<string, string> attribute in diagnostic.Attributes) {
                if (attribute.Value == null) {
                    throw new JsonException($"Document diagnostic at index {index} has a null attribute value for '{attribute.Key}'.");
                }
            }
        }
    }

    private static void EnsureKindSupported(int schemaVersion, ReaderInputKind kind) {
        bool requiresVersion6 = kind == ReaderInputKind.Calendar || kind == ReaderInputKind.VCard;
        bool requiresVersion7 = kind == ReaderInputKind.Opml || kind == ReaderInputKind.DocBook;
        bool requiresVersion8 = kind == ReaderInputKind.IWork;
        bool requiresVersion10 = kind == ReaderInputKind.Xps;
        bool requiresVersion11 = kind == ReaderInputKind.Chm;
        bool requiresVersion12 = kind == ReaderInputKind.DjVu;
        bool requiresVersion13 = kind == ReaderInputKind.Dbf;
        bool requiresVersion14 = kind == ReaderInputKind.Publisher;
        bool requiresVersion15 = kind == ReaderInputKind.Toml;
        if (!Enum.IsDefined(typeof(ReaderInputKind), kind) ||
            schemaVersion < 6 && requiresVersion6 ||
            schemaVersion < 7 && requiresVersion7 ||
            schemaVersion < 8 && requiresVersion8 ||
            schemaVersion < 10 && requiresVersion10 ||
            schemaVersion < 11 && requiresVersion11 ||
            schemaVersion < 12 && requiresVersion12 ||
            schemaVersion < 13 && requiresVersion13 ||
            schemaVersion < 14 && requiresVersion14 ||
            schemaVersion < 15 && requiresVersion15 ||
            schemaVersion < 16 && kind == ReaderInputKind.Comic ||
            schemaVersion < 17 && kind == ReaderInputKind.Fb2 ||
            schemaVersion < 18 && kind == ReaderInputKind.Mobi ||
            schemaVersion < 19 && kind == ReaderInputKind.Access ||
            schemaVersion < 20 && kind == ReaderInputKind.Project) {
            throw new JsonException(
                $"Reader input kind '{kind}' is not supported by document read result schema version {schemaVersion}.");
        }
    }

    private static void EnsureChunkKindsSupported(int schemaVersion, IReadOnlyList<ReaderChunk>? chunks) {
        if (chunks == null) return;
        for (int index = 0; index < chunks.Count; index++) {
            ReaderChunk? chunk = chunks[index];
            if (chunk != null) EnsureKindSupported(schemaVersion, chunk.Kind);
        }
    }

    private static string? TryReadSchemaId(JsonElement root) {
        if (!root.TryGetProperty("schemaId", out JsonElement property) ||
            property.ValueKind != JsonValueKind.String) {
            return null;
        }
        return property.GetString();
    }

    private static int TryReadSchemaVersion(JsonElement root) {
        if (!root.TryGetProperty("schemaVersion", out JsonElement property) ||
            property.ValueKind != JsonValueKind.Number ||
            !property.TryGetInt32(out int version)) {
            return 0;
        }
        return version;
    }

    private static OfficeDocumentReadResult NormalizeDeserializedResult(OfficeDocumentReadResult result) {
        result.SchemaId = OfficeDocumentReadResultSchema.Id;
        result.SchemaVersion = OfficeDocumentReadResultSchema.CurrentVersion;
        result.Source ??= new OfficeDocumentSource();
        result.CapabilitiesUsed ??= Array.Empty<string>();
        result.Chunks ??= Array.Empty<ReaderChunk>();
        result.Metadata ??= Array.Empty<OfficeDocumentMetadataEntry>();
        result.Pages ??= Array.Empty<OfficeDocumentPage>();
        result.Blocks ??= Array.Empty<OfficeDocumentBlock>();
        result.Tables ??= Array.Empty<ReaderTable>();
        result.Assets ??= Array.Empty<OfficeDocumentAsset>();
        result.Links ??= Array.Empty<OfficeDocumentLink>();
        result.Forms ??= Array.Empty<OfficeDocumentFormField>();
        result.OcrCandidates ??= Array.Empty<OfficeDocumentOcrCandidate>();
        result.Visuals ??= Array.Empty<ReaderVisual>();
        result.Diagnostics ??= Array.Empty<OfficeDocumentDiagnostic>();
        result.NestedDocuments ??= Array.Empty<OfficeDocumentNestedResult>();
        RestoreChunkProjections(result);
        foreach (var nested in result.NestedDocuments) NormalizeDeserializedResult(nested.Document);
        return result;
    }

    // Blocks promoted from chunks carry the chunk's identifier and location. The transport has no other link between
    // them, and without it the text projection repeats tables and breaks continued lines.
    private static void RestoreChunkProjections(OfficeDocumentReadResult result) {
        if (result.Chunks.Count == 0) return;
        var chunks = new ChunkProjectionIndex(result.Chunks);
        foreach (OfficeDocumentBlock block in OfficeDocumentModelTraversal.BlockInstances(result)) {
            if (string.IsNullOrEmpty(block.Id)) continue;
            block.ChunkProjection = chunks.Find(block);
        }
    }

    /// <summary>
    /// Finds the first chunk with a block's identifier, text and source container without comparing every chunk that
    /// shares the identifier. As in <see cref="OfficeDocumentModelTraversal.SameContainerWhenKnown"/>, a part of the
    /// container that either side leaves out matches, so chunks are indexed for each combination of known parts.
    /// </summary>
    private sealed class ChunkProjectionIndex {
        private readonly IReadOnlyList<ReaderChunk> _chunks;
        private readonly int[] _chunkParts;
        private readonly Dictionary<int, Dictionary<(string, string?, int, string?, int?, int?, string?), int>> _indexes = new();

        internal ChunkProjectionIndex(IReadOnlyList<ReaderChunk> chunks) {
            _chunks = chunks;
            _chunkParts = chunks.Where(static chunk => chunk != null).Select(static chunk => KnownParts(chunk.Location)).Distinct().ToArray();
        }

        internal ReaderChunk? Find(OfficeDocumentBlock block) {
            int blockParts = KnownParts(block.Location);
            if (!_indexes.TryGetValue(blockParts, out var index)) _indexes.Add(blockParts, index = Build(blockParts));
            int first = int.MaxValue;
            foreach (int chunkParts in _chunkParts) {
                if (index.TryGetValue(Key(block.Id, block.Text, chunkParts, block.Location, blockParts), out int match)) first = Math.Min(first, match);
            }
            return first == int.MaxValue ? null : _chunks[first];
        }

        private Dictionary<(string, string?, int, string?, int?, int?, string?), int> Build(int blockParts) {
            var index = new Dictionary<(string, string?, int, string?, int?, int?, string?), int>();
            for (int position = 0; position < _chunks.Count; position++) {
                ReaderChunk chunk = _chunks[position];
                if (chunk == null) continue;
                var key = Key(DocumentReaderEngine.BuildChunkBlockId(chunk, position), chunk.Text, KnownParts(chunk.Location), chunk.Location, blockParts);
                if (!index.ContainsKey(key)) index.Add(key, position);
            }
            return index;
        }

        private static int KnownParts(ReaderLocation location) =>
            (string.IsNullOrWhiteSpace(location.Path) ? 0 : 1) | (location.PageNumber.HasValue ? 2 : 0)
            | (location.Slide.HasValue ? 4 : 0) | (string.IsNullOrWhiteSpace(location.Sheet) ? 0 : 8);

        // Only the parts known on both sides are compared.
        private static (string, string?, int, string?, int?, int?, string?) Key(string id, string? text, int chunkParts, ReaderLocation location, int blockParts) {
            int shared = chunkParts & blockParts;
            return (id, text, chunkParts, (shared & 1) != 0 ? location.Path : null, (shared & 2) != 0 ? location.PageNumber : null,
                (shared & 4) != 0 ? location.Slide : null, (shared & 8) != 0 ? location.Sheet : null);
        }
    }

    private static object ProjectResult(OfficeDocumentReadResult result) {
        return new {
            schemaId = string.IsNullOrWhiteSpace(result.SchemaId) ? OfficeDocumentReadResultSchema.Id : result.SchemaId,
            schemaVersion = result.SchemaVersion == 0 ? OfficeDocumentReadResultSchema.CurrentVersion : result.SchemaVersion,
            kind = result.Kind.ToString(),
            source = ProjectSource(result.Source ?? new OfficeDocumentSource()),
            capabilitiesUsed = OrEmpty(result.CapabilitiesUsed),
            markdown = result.Markdown,
            html = result.Html,
            json = result.Json,
            chunks = ProjectCollection(result.Chunks, ProjectChunk),
            metadata = ProjectCollection(result.Metadata, ProjectMetadataEntry),
            pages = ProjectCollection(result.Pages, ProjectPage),
            blocks = ProjectCollection(result.Blocks, ProjectBlock),
            tables = ProjectCollection(result.Tables, ProjectTable),
            assets = ProjectCollection(result.Assets, ProjectAsset),
            links = ProjectCollection(result.Links, ProjectLink),
            forms = ProjectCollection(result.Forms, ProjectForm),
            ocrCandidates = ProjectCollection(result.OcrCandidates, ProjectOcrCandidate),
            visuals = ProjectCollection(result.Visuals, ProjectVisual),
            diagnostics = ProjectCollection(result.Diagnostics, ProjectDiagnostic)
        };
    }

    private static object ProjectMetadataEntry(OfficeDocumentMetadataEntry entry) {
        return new {
            id = entry.Id,
            category = entry.Category,
            name = entry.Name,
            value = entry.Value,
            valueType = entry.ValueType,
            sourceObjectId = entry.SourceObjectId,
            location = ProjectLocation(entry.Location),
            attributes = ProjectAttributes(entry.Attributes)
        };
    }

    private static object ProjectSource(OfficeDocumentSource source) {
        return new {
            path = source.Path,
            sourceId = source.SourceId,
            sourceHash = source.SourceHash,
            lastWriteUtc = source.LastWriteUtc,
            lengthBytes = source.Length,
            title = source.Title,
            author = source.Author,
            subject = source.Subject,
            keywords = source.Keywords
        };
    }

    private static object ProjectChunk(ReaderChunk chunk) {
        return new {
            id = chunk.Id,
            kind = chunk.Kind.ToString(),
            location = ProjectLocation(chunk.Location),
            sourceId = chunk.SourceId,
            sourceHash = chunk.SourceHash,
            chunkHash = chunk.ChunkHash,
            sourceLastWriteUtc = chunk.SourceLastWriteUtc,
            sourceLengthBytes = chunk.SourceLength,
            tokenEstimate = chunk.TokenEstimate,
            text = chunk.Text,
            markdown = chunk.Markdown,
            tables = ProjectNullableCollection(chunk.Tables, ProjectTable),
            visuals = ProjectNullableCollection(chunk.Visuals, ProjectVisual),
            formFields = ProjectNullableCollection(chunk.FormFields, ProjectFormField),
            actions = ProjectNullableCollection(chunk.Actions, ProjectAction),
            diagnostics = ProjectChunkDiagnostics(chunk.Diagnostics),
            warnings = chunk.Warnings
        };
    }

    private static object ProjectPage(OfficeDocumentPage page) {
        return new {
            number = page.Number,
            name = page.Name,
            width = page.Width,
            height = page.Height,
            rotationDegrees = page.RotationDegrees,
            location = ProjectLocation(page.Location),
            blocks = ProjectCollection(page.Blocks, ProjectBlock),
            tables = ProjectCollection(page.Tables, ProjectTable),
            assets = ProjectCollection(page.Assets, ProjectAsset),
            links = ProjectCollection(page.Links, ProjectLink),
            forms = ProjectCollection(page.Forms, ProjectForm),
            ocrCandidates = ProjectCollection(page.OcrCandidates, ProjectOcrCandidate)
        };
    }

    private static object ProjectBlock(OfficeDocumentBlock block) {
        return new {
            id = block.Id,
            kind = block.Kind,
            text = block.Text,
            level = block.Level,
            marker = block.Marker,
            listIndex = block.ListIndex,
            listId = block.ListId,
            location = ProjectLocation(block.Location),
            recognition = block.Recognition,
            region = ProjectRegion(block.Region)
        };
    }

    private static object ProjectTable(ReaderTable table) {
        return new {
            title = table.Title,
            kind = table.Kind,
            callId = table.CallId,
            summary = table.Summary,
            payloadHash = table.PayloadHash,
            location = ProjectLocation(table.Location),
            columns = OrEmpty(table.Columns),
            generatedColumns = table.GeneratedColumns,
            columnProfiles = ProjectCollection(table.ColumnProfiles, ProjectColumnProfile),
            diagnostics = ProjectTableDiagnostics(table.Diagnostics),
            rows = ProjectRows(table.Rows),
            mergedCells = table.MergedCells.Count == 0 ? null : ProjectCollection(table.MergedCells, ProjectMergedCell),
            totalRowCount = table.TotalRowCount,
            truncated = table.Truncated
        };
    }

    private static object ProjectMergedCell(ReaderTableMergedCell cell) {
        return new {
            rowIndex = cell.RowIndex,
            columnIndex = cell.ColumnIndex,
            rowSpan = cell.RowSpan,
            columnSpan = cell.ColumnSpan
        };
    }

    private static object ProjectColumnProfile(ReaderTableColumnProfile profile) {
        return new {
            index = profile.Index,
            name = profile.Name,
            kind = profile.Kind.ToString(),
            nonEmptyCellCount = profile.NonEmptyCellCount,
            numericCellCount = profile.NumericCellCount,
            confidence = profile.Confidence,
            isNumeric = profile.IsNumeric
        };
    }

    private static object ProjectAsset(OfficeDocumentAsset asset) {
        return new {
            id = asset.Id,
            kind = asset.Kind,
            mediaType = asset.MediaType,
            extension = asset.Extension,
            fileName = asset.FileName,
            altText = asset.AltText,
            title = asset.Title,
            width = asset.Width,
            height = asset.Height,
            lengthBytes = asset.Length,
            payloadHash = asset.PayloadHash,
            sourceObjectId = asset.SourceObjectId,
            location = ProjectLocation(asset.Location),
            region = ProjectRegion(asset.Region)
        };
    }

    private static object ProjectLink(OfficeDocumentLink link) {
        return new {
            id = link.Id,
            kind = link.Kind,
            uri = link.Uri,
            destinationName = link.DestinationName,
            destinationPageNumber = link.DestinationPageNumber,
            destinationMode = link.DestinationMode,
            destinationTop = link.DestinationTop,
            destinationLeft = link.DestinationLeft,
            destinationBottom = link.DestinationBottom,
            destinationRight = link.DestinationRight,
            namedAction = link.NamedAction,
            remoteFile = link.RemoteFile,
            remoteDestinationName = link.RemoteDestinationName,
            remoteDestinationPageNumber = link.RemoteDestinationPageNumber,
            remoteDestinationMode = link.RemoteDestinationMode,
            remoteDestinationTop = link.RemoteDestinationTop,
            remoteDestinationLeft = link.RemoteDestinationLeft,
            remoteDestinationBottom = link.RemoteDestinationBottom,
            remoteDestinationRight = link.RemoteDestinationRight,
            text = link.Text,
            location = ProjectLocation(link.Location),
            region = ProjectRegion(link.Region)
        };
    }

    private static object ProjectForm(OfficeDocumentFormField form) {
        return new {
            id = form.Id,
            name = form.Name,
            kind = form.Kind,
            value = form.Value,
            isReadOnly = form.IsReadOnly,
            isRequired = form.IsRequired,
            location = ProjectLocation(form.Location),
            region = ProjectRegion(form.Region)
        };
    }

    private static object ProjectVisual(ReaderVisual visual) {
        return new {
            kind = visual.Kind,
            language = visual.Language,
            content = visual.Content,
            payloadHash = visual.PayloadHash,
            sourceName = visual.SourceName,
            mimeType = visual.MimeType,
            width = visual.Width,
            height = visual.Height,
            x = visual.X,
            y = visual.Y,
            placedWidth = visual.PlacedWidth,
            placedHeight = visual.PlacedHeight,
            placementCount = visual.PlacementCount,
            hasGeometry = visual.HasGeometry,
            isAxisAligned = visual.IsAxisAligned,
            location = ProjectLocation(visual.Location)
        };
    }

    private static object ProjectFormField(ReaderFormField field) {
        return new {
            name = field.Name,
            partialName = field.PartialName,
            alternateName = field.AlternateName,
            mappingName = field.MappingName,
            fieldType = field.FieldType,
            kind = field.Kind.ToString(),
            value = field.Value,
            values = OrEmpty(field.Values),
            defaultValue = field.DefaultValue,
            defaultValues = OrEmpty(field.DefaultValues),
            maxLength = field.MaxLength,
            isReadOnly = field.IsReadOnly,
            isRequired = field.IsRequired,
            isNoExport = field.IsNoExport,
            isMultiline = field.IsMultiline,
            isPassword = field.IsPassword,
            isComb = field.IsComb,
            optionCount = field.OptionCount,
            selectedOptionCount = field.SelectedOptionCount,
            widgetCount = field.WidgetCount,
            pageNumbers = OrEmpty(field.PageNumbers),
            widgets = ProjectCollection(field.Widgets, ProjectFormWidget)
        };
    }

    private static object ProjectFormWidget(ReaderFormWidget widget) {
        return new {
            fieldName = widget.FieldName,
            pageNumber = widget.PageNumber,
            x1 = widget.X1,
            y1 = widget.Y1,
            x2 = widget.X2,
            y2 = widget.Y2,
            width = widget.Width,
            height = widget.Height,
            appearanceState = widget.AppearanceState,
            isHidden = widget.IsHidden,
            isPrint = widget.IsPrint,
            isReadOnly = widget.IsReadOnly,
            normalAppearanceStateCount = widget.NormalAppearanceStateCount,
            normalAppearanceStates = OrEmpty(widget.NormalAppearanceStates)
        };
    }

    private static object ProjectAction(ReaderActionSummary action) {
        return new {
            scope = action.Scope.ToString(),
            actionType = action.ActionType,
            source = action.Source,
            name = action.Name,
            triggerName = action.TriggerName,
            actionPath = action.ActionPath,
            pageNumber = action.PageNumber,
            isChainedAction = action.IsChainedAction,
            isPotentiallyUnsafe = action.IsPotentiallyUnsafe,
            destinationPageNumber = action.DestinationPageNumber,
            destinationMode = action.DestinationMode,
            destinationTop = action.DestinationTop,
            destinationLeft = action.DestinationLeft,
            destinationBottom = action.DestinationBottom,
            destinationRight = action.DestinationRight
        };
    }

    private static object? ProjectChunkDiagnostics(ReaderChunkDiagnostics? diagnostics) {
        if (diagnostics == null) return null;

        return new {
            sourceKind = diagnostics.SourceKind,
            pageCount = diagnostics.PageCount,
            selectedPageCount = diagnostics.SelectedPageCount,
            pageNumber = diagnostics.PageNumber,
            tableCount = diagnostics.TableCount,
            tableGeometryCount = diagnostics.TableGeometryCount,
            tableGeometryCoverage = diagnostics.TableGeometryCoverage,
            minTableConfidence = diagnostics.MinTableConfidence,
            averageTableConfidence = diagnostics.AverageTableConfidence,
            lowConfidenceTableCount = diagnostics.LowConfidenceTableCount,
            numericTableColumnCount = diagnostics.NumericTableColumnCount,
            unnamedTableColumnCount = diagnostics.UnnamedTableColumnCount,
            missingTableCellCount = diagnostics.MissingTableCellCount,
            imageCount = diagnostics.ImageCount,
            imageGeometryCount = diagnostics.ImageGeometryCount,
            imageGeometryCoverage = diagnostics.ImageGeometryCoverage,
            imageNonAxisAlignedCount = diagnostics.ImageNonAxisAlignedCount,
            imageNonAxisAlignedCoverage = diagnostics.ImageNonAxisAlignedCoverage,
            linkCount = diagnostics.LinkCount,
            hasXmpMetadata = diagnostics.HasXmpMetadata,
            outputIntentCount = diagnostics.OutputIntentCount,
            attachmentCount = diagnostics.AttachmentCount,
            hasTaggedContent = diagnostics.HasTaggedContent,
            taggedStructureElementCount = diagnostics.TaggedStructureElementCount,
            taggedMarkedContentReferenceCount = diagnostics.TaggedMarkedContentReferenceCount,
            optionalContentGroupCount = diagnostics.OptionalContentGroupCount,
            optionalContentInitiallyHiddenCount = diagnostics.OptionalContentInitiallyHiddenCount,
            optionalContentLockedCount = diagnostics.OptionalContentLockedCount,
            hasOpenAction = diagnostics.HasOpenAction,
            hasCatalogActions = diagnostics.HasCatalogActions,
            hasPageActions = diagnostics.HasPageActions,
            hasAnnotationActions = diagnostics.HasAnnotationActions,
            hasActiveContent = diagnostics.HasActiveContent,
            potentiallyUnsafeActionCount = diagnostics.PotentiallyUnsafeActionCount,
            javaScriptActionCount = diagnostics.JavaScriptActionCount,
            launchActionCount = diagnostics.LaunchActionCount,
            submitFormActionCount = diagnostics.SubmitFormActionCount,
            importDataActionCount = diagnostics.ImportDataActionCount,
            catalogActionCount = diagnostics.CatalogActionCount,
            pageActionCount = diagnostics.PageActionCount,
            selectedPageActionCount = diagnostics.SelectedPageActionCount,
            annotationActionCount = diagnostics.AnnotationActionCount,
            selectedAnnotationActionCount = diagnostics.SelectedAnnotationActionCount,
            formFieldCount = diagnostics.FormFieldCount,
            formWidgetCount = diagnostics.FormWidgetCount,
            selectedFormWidgetCount = diagnostics.SelectedFormWidgetCount,
            selectedFormWidgetAppearanceStateCount = diagnostics.SelectedFormWidgetAppearanceStateCount,
            selectedFormWidgetAppearanceStateCoverage = diagnostics.SelectedFormWidgetAppearanceStateCoverage,
            selectedFormWidgetNormalAppearanceStateCount = diagnostics.SelectedFormWidgetNormalAppearanceStateCount,
            hasSecurityState = diagnostics.HasSecurityState,
            hasEncryption = diagnostics.HasEncryption,
            hasSignatures = diagnostics.HasSignatures,
            hasIncrementalUpdates = diagnostics.HasIncrementalUpdates,
            revisionCount = diagnostics.RevisionCount,
            requiresAppendOnlyMutation = diagnostics.RequiresAppendOnlyMutation
        };
    }

    private static object? ProjectTableDiagnostics(ReaderTableDiagnostics? diagnostics) {
        if (diagnostics == null) return null;

        return new {
            confidence = diagnostics.Confidence,
            schemaConfidence = diagnostics.SchemaConfidence,
            cellCompleteness = diagnostics.CellCompleteness,
            columnGeometryConfidence = diagnostics.ColumnGeometryConfidence,
            sourceRowCount = diagnostics.SourceRowCount,
            expectedCellCount = diagnostics.ExpectedCellCount,
            filledCellCount = diagnostics.FilledCellCount,
            missingCellCount = diagnostics.MissingCellCount,
            xStart = diagnostics.XStart,
            xEnd = diagnostics.XEnd,
            yTop = diagnostics.YTop,
            yBottom = diagnostics.YBottom,
            width = diagnostics.Width,
            height = diagnostics.Height,
            hasGeometry = diagnostics.HasGeometry
        };
    }

    private static object ProjectOcrCandidate(OfficeDocumentOcrCandidate candidate) {
        return new {
            id = candidate.Id,
            kind = candidate.Kind,
            reason = candidate.Reason,
            confidence = candidate.Confidence,
            assetId = candidate.AssetId,
            imageCount = candidate.ImageCount,
            textBlockCount = candidate.TextBlockCount,
            location = ProjectLocation(candidate.Location),
            region = ProjectRegion(candidate.Region)
        };
    }

    private static object ProjectDiagnostic(OfficeDocumentDiagnostic diagnostic) {
        return new {
            severity = diagnostic.Severity.ToString(),
            category = diagnostic.Category.ToString(),
            code = diagnostic.Code,
            message = diagnostic.Message,
            source = diagnostic.Source,
            isRecoverable = diagnostic.IsRecoverable,
            location = ProjectLocation(diagnostic.Location),
            attributes = ProjectAttributes(diagnostic.Attributes)
        };
    }

    private static object? ProjectLocation(ReaderLocation? location) {
        if (location == null) return null;

        return new {
            path = location.Path,
            blockIndex = location.BlockIndex,
            logicalOrder = location.LogicalOrder,
            sourceBlockIndex = location.SourceBlockIndex,
            startLine = location.StartLine,
            endLine = location.EndLine,
            normalizedStartLine = location.NormalizedStartLine,
            normalizedEndLine = location.NormalizedEndLine,
            headingPath = location.HeadingPath,
            hierarchyHeadingPath = location.HierarchyHeadingPath,
            headingSlug = location.HeadingSlug,
            sourceBlockKind = location.SourceBlockKind,
            blockAnchor = location.BlockAnchor,
            sheet = location.Sheet,
            a1Range = location.A1Range,
            slide = location.Slide,
            page = location.PageNumber,
            tableIndex = location.TableIndex
        };
    }

    private static object? ProjectRegion(OfficeDocumentRegion? region) {
        if (region == null) return null;

        return new {
            x = region.X,
            y = region.Y,
            width = region.Width,
            height = region.Height
        };
    }

    private static IReadOnlyList<IReadOnlyList<string>> ProjectRows(IReadOnlyList<IReadOnlyList<string>>? rows) {
        return rows ?? Array.Empty<IReadOnlyList<string>>();
    }

    private static IReadOnlyDictionary<string, string> ProjectAttributes(IReadOnlyDictionary<string, string>? attributes) {
        var sorted = new SortedDictionary<string, string>(StringComparer.Ordinal);
        if (attributes == null || attributes.Count == 0) {
            return sorted;
        }

        foreach (KeyValuePair<string, string> attribute in attributes) {
            sorted[attribute.Key] = attribute.Value;
        }

        return sorted;
    }

    private static IReadOnlyList<object> ProjectCollection<T>(IReadOnlyList<T>? values, Func<T, object> projector) {
        if (values == null || values.Count == 0) {
            return Array.Empty<object>();
        }

        var projected = new object[values.Count];
        for (int i = 0; i < values.Count; i++) {
            if (ReferenceEquals(values[i], null)) {
                throw new JsonException($"Document transport collection contains a null item at index {i}.");
            }
            projected[i] = projector(values[i]);
        }

        return projected;
    }

    private static IReadOnlyList<object>? ProjectNullableCollection<T>(IReadOnlyList<T>? values, Func<T, object> projector) {
        return values == null ? null : ProjectCollection(values, projector);
    }

    private static IReadOnlyList<T> OrEmpty<T>(IReadOnlyList<T>? values) {
        return values ?? Array.Empty<T>();
    }
}
