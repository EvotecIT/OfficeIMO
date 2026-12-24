namespace OfficeIMO.OneNote;

internal static partial class OneNotePackageStoreReader {
    private static List<PackageDecodedObject> ReadObjectGroup(
        Stream stream,
        PackageDataElement group,
        OneNoteLoadOptions options) {
        FssHttpStreamObject declarationsNode = RequireExactlyOne(
            group.Node.Children,
            item => item.Type == 0x1D,
            "ONENOTE_PACKAGE_OBJECT_DECLARATIONS",
            "An object group must contain exactly one declarations container.",
            group.Node.HeaderOffset);
        FssHttpStreamObject dataNode = RequireExactlyOne(
            group.Node.Children,
            item => item.Type == 0x1E,
            "ONENOTE_PACKAGE_OBJECT_DATA",
            "An object group must contain exactly one data container.",
            group.Node.HeaderOffset);
        PackageObjectDeclaration[] declarations = declarationsNode.Children
            .Where(item => item.Type == 0x18 || item.Type == 0x05)
            .Select(item => ReadDeclaration(stream, item, options))
            .ToArray();
        FssHttpStreamObject[] dataItems = dataNode.Children
            .Where(item => item.Type == 0x16 || item.Type == 0x1C)
            .ToArray();
        if (declarations.Length != dataItems.Length) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_OBJECT_PAIRING", "An object group has unequal declaration and data counts.", group.Node.HeaderOffset);
        }

        var objects = new Dictionary<PackageGuidKey, PackageObjectAccumulator>();
        var order = new List<PackageObjectAccumulator>();
        for (int index = 0; index < declarations.Length; index++) {
            PackageObjectDeclaration declaration = declarations[index];
            FssHttpStreamObject dataItem = dataItems[index];
            PackageObjectData data = ReadObjectData(stream, dataItem, options);
            if (declaration.ObjectReferences != (ulong)data.ObjectReferences.Count || declaration.CellReferences != (ulong)data.CellReferences.Count) {
                throw OneNoteInput.Invalid("ONENOTE_PACKAGE_REFERENCE_COUNT", "An object declaration does not match its data reference counts.", declaration.Offset);
            }
            if (declaration.DataSize.HasValue && declaration.DataSize.Value != (ulong)(data.Data?.Length ?? 0)) {
                throw OneNoteInput.Invalid("ONENOTE_PACKAGE_OBJECT_SIZE", "An object declaration does not match its object-data size.", declaration.Offset);
            }
            PackageGuidKey key = new PackageGuidKey(declaration.ObjectId);
            if (!objects.TryGetValue(key, out PackageObjectAccumulator? accumulator)) {
                accumulator = new PackageObjectAccumulator(declaration.ObjectId, declaration.Offset);
                objects.Add(key, accumulator);
                order.Add(accumulator);
            }
            accumulator.ReferenceCount = Math.Max(accumulator.ReferenceCount, ToReferenceCount(declaration.ObjectReferences, declaration.CellReferences));
            if (declaration.PartitionId == 4) {
                if (data.Data == null || data.Data.Length != 4) {
                    throw OneNoteInput.Invalid("ONENOTE_PACKAGE_JCID", "Static object metadata does not contain a four-byte JCID.", dataItem.DataOffset);
                }
                accumulator.Jcid = OneNoteBinary.ReadUInt32(data.Data, 0);
            } else if (declaration.PartitionId == 1) {
                accumulator.PropertyData = data.Data;
                accumulator.ObjectReferences = data.ObjectReferences;
                accumulator.CellReferences = data.CellReferences;
            } else if (declaration.PartitionId == 2) {
                accumulator.BlobElementId = data.BlobElementId ?? declaration.BlobElementId;
            }
        }

        var decoded = new List<PackageDecodedObject>(order.Count);
        foreach (PackageObjectAccumulator accumulator in order) {
            OneNotePropertySet? propertySet = null;
            // File-data objects carry an ObjectSpaceObjectPropSet in FSSHTTP even
            // though their JCID does not set the IsPropertySet flag.
            if (accumulator.PropertyData != null) {
                Dictionary<uint, OneNoteExtendedGuid> mappings = BuildCompactIdMappings(
                    accumulator.PropertyData,
                    accumulator.ObjectReferences,
                    accumulator.CellReferences,
                    options,
                    accumulator.Offset);
                propertySet = OneNotePropertySetReader.Read(accumulator.PropertyData, mappings, options, (ulong)Math.Max(0, accumulator.Offset));
            }
            decoded.Add(new PackageDecodedObject(accumulator, propertySet));
        }
        return decoded;
    }

    private static void DeclareObjects(
        Stream stream,
        List<PackageDecodedObject> objects,
        PackageRevisionElement revision,
        IReadOnlyDictionary<PackageGuidKey, PackageDataElement> blobs,
        PackageGraph graph,
        HashSet<PackageGuidKey> seenObjects,
        HashSet<Guid> fileDataIds,
        OneNoteLoadOptions options) {
        foreach (PackageDecodedObject item in objects) {
            PackageObjectAccumulator accumulator = item.Source;
            if (graph.Objects.Count >= options.MaxObjects) {
                throw OneNoteInput.Limit("ONENOTE_OBJECT_LIMIT", nameof(OneNoteLoadOptions.MaxObjects), options.MaxObjects, "The object declaration limit was exceeded.");
            }
            var jcid = new OneNoteJcid(accumulator.Jcid);
            var declarationNode = new OneNoteFileNode(0, 0, 0, 0, OneNoteFileNodeBaseType.Inline, accumulator.Offset, null, Array.Empty<byte>());
            var record = new OneNoteRevisionStoreObject(accumulator.Id, jcid, declarationNode) {
                ReferenceCount = accumulator.ReferenceCount,
                RevisionId = revision.Manifest.Id,
                IsRevision = !seenObjects.Add(new PackageGuidKey(accumulator.Id))
            };
            if (accumulator.PropertyData != null) {
                if (!revision.CellId.HasValue) {
                    throw OneNoteInput.Invalid("ONENOTE_PACKAGE_OBJECT_SPACE", "A property-set object is not associated with a storage cell.", accumulator.Offset);
                }
                record.SetRawPropertyBytes(accumulator.PropertyData);
                record.PropertySet = item.PropertySet;
                ApplyFileDataProperties(record);
            }
            graph.Objects.Add(record);

            if (jcid.IsFileData && accumulator.BlobElementId != null && record.FileDataReference != null &&
                TryParseFileDataGuid(record.FileDataReference, out Guid fileDataId) &&
                !fileDataIds.Contains(fileDataId) &&
                blobs.TryGetValue(new PackageGuidKey(accumulator.BlobElementId), out PackageDataElement? blobElement)) {
                FssHttpStreamObject blobNode = RequireExactlyOne(
                    blobElement.Node.Children,
                    item => item.Type == 0x02,
                    "ONENOTE_PACKAGE_BLOB",
                    "An object-data BLOB element must contain exactly one BLOB payload.",
                    blobElement.Node.HeaderOffset);
                ulong blobLength = FssHttpStreamObjectReader.ReadBinaryItemLength(stream, blobNode, "object-data BLOB");
                if (blobLength > (ulong)options.MaxAssetBytes ||
                    graph.TotalAssetBytes > options.MaxTotalAssetBytes - (long)blobLength) {
                    bool single = blobLength > (ulong)options.MaxAssetBytes;
                    throw OneNoteInput.Limit("ONENOTE_ASSET_LIMIT",
                        single ? nameof(OneNoteLoadOptions.MaxAssetBytes) : nameof(OneNoteLoadOptions.MaxTotalAssetBytes),
                        single ? options.MaxAssetBytes : options.MaxTotalAssetBytes,
                        "An embedded OneNote asset exceeds the configured materialization limits.");
                }
                byte[] bytes = FssHttpStreamObjectReader.ReadBinaryItem(stream, blobNode, (ulong)options.MaxAssetBytes, "object-data BLOB");
                graph.TotalAssetBytes += bytes.LongLength;
                fileDataIds.Add(fileDataId);
                graph.FileDataObjects.Add(new OneNoteFileDataStoreObject(fileDataId, OneNoteBinaryPayload.FromOwnedBytes(bytes)));
            }
        }
    }

    private static PackageObjectDeclaration ReadDeclaration(Stream stream, FssHttpStreamObject item, OneNoteLoadOptions options) {
        byte[] data = FssHttpStreamObjectReader.ReadData(stream, item, 256, "object declaration");
        var cursor = new FssHttpDataCursor(data, item.DataOffset);
        OneNoteExtendedGuid objectId = cursor.ReadExtendedGuid();
        OneNoteExtendedGuid? blobId = item.Type == 0x05 ? cursor.ReadExtendedGuid() : null;
        ulong partition = cursor.ReadCompactUInt64();
        ulong? dataSize = item.Type == 0x18 ? cursor.ReadCompactUInt64() : (ulong?)null;
        ulong objectReferences = cursor.ReadCompactUInt64();
        ulong cellReferences = cursor.ReadCompactUInt64();
        cursor.EnsureEnd("object declaration");
        if (partition > uint.MaxValue || objectReferences > (ulong)options.MaxObjects || cellReferences > (ulong)options.MaxObjects) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_OBJECT_DECLARATION", "An object declaration contains an unsupported partition or excessive reference count.", item.DataOffset);
        }
        return new PackageObjectDeclaration(objectId, blobId, partition, dataSize, objectReferences, cellReferences, item.DataOffset);
    }

    private static PackageObjectData ReadObjectData(Stream stream, FssHttpStreamObject item, OneNoteLoadOptions options) {
        ulong max = (ulong)Math.Min(options.MaxInputBytes, int.MaxValue);
        byte[] raw = FssHttpStreamObjectReader.ReadData(stream, item, max, "object data");
        var cursor = new FssHttpDataCursor(raw, item.DataOffset);
        IReadOnlyList<OneNoteExtendedGuid> objectReferences = cursor.ReadExtendedGuidArray(options.MaxObjects);
        IReadOnlyList<FssHttpCellId> cellReferences = cursor.ReadCellIdArray(options.MaxObjects);
        if (item.Type == 0x16) {
            byte[] data = cursor.ReadBinaryItem((long)max);
            cursor.EnsureEnd("object data");
            return new PackageObjectData(objectReferences, cellReferences, data, null);
        }
        OneNoteExtendedGuid blobId = cursor.ReadExtendedGuid();
        cursor.EnsureEnd("object-data BLOB reference");
        return new PackageObjectData(objectReferences, cellReferences, null, blobId);
    }

    private static Dictionary<uint, OneNoteExtendedGuid> BuildCompactIdMappings(
        byte[] propertyData,
        IReadOnlyList<OneNoteExtendedGuid> objectReferences,
        IReadOnlyList<FssHttpCellId> cellReferences,
        OneNoteLoadOptions options,
        long offset) {
        int position = 0;
        PackageCompactStream oids = ReadCompactStream(propertyData, ref position, options, offset);
        PackageCompactStream osids = PackageCompactStream.Empty;
        PackageCompactStream contexts = PackageCompactStream.Empty;
        if (!oids.OsidStreamNotPresent) {
            osids = ReadCompactStream(propertyData, ref position, options, offset);
            if (osids.ExtendedStreamsPresent) contexts = ReadCompactStream(propertyData, ref position, options, offset);
        }

        // The cell references list the OSIDs' cells first, then the ContextIDs' cells, in stream order.
        IReadOnlyList<uint> osidIds = osids.CompactIds;
        IReadOnlyList<uint> contextIds = contexts.CompactIds;
        // Omitted null cells must be removed before locating the boundary between the two streams.
        if (cellReferences.Count != osidIds.Count + contextIds.Count) {
            osidIds = osidIds.Where(compact => compact != 0).ToArray();
            contextIds = contextIds.Where(compact => compact != 0).ToArray();
        }
        int osidCount = Math.Min(osidIds.Count, cellReferences.Count);
        OneNoteExtendedGuid[] osidReferences = cellReferences.Take(osidCount).Select(cell => cell.Second).ToArray();
        OneNoteExtendedGuid[] contextReferences = cellReferences.Skip(osidCount).Select(cell => cell.First).ToArray();
        var mappings = new Dictionary<uint, OneNoteExtendedGuid>();
        AddMappings(mappings, oids.CompactIds, objectReferences, offset, "object");
        AddMappings(mappings, osidIds, osidReferences, offset, "object-space");
        AddMappings(mappings, contextIds, contextReferences, offset, "context");
        return mappings;
    }

    private static PackageCompactStream ReadCompactStream(byte[] data, ref int position, OneNoteLoadOptions options, long offset) {
        if (position > data.Length - 4) throw OneNoteInput.Invalid("ONENOTE_PACKAGE_OBJECT_STREAM", "A property reference stream is truncated.", offset + position);
        uint header = OneNoteBinary.ReadUInt32(data, position);
        position += 4;
        int count = (int)(header & 0x00FFFFFFU);
        if ((header & 0x3F000000U) != 0 || count > options.MaxObjects || position > data.Length - checked(count * 4)) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_OBJECT_STREAM", "A property reference stream is invalid or exceeds configured limits.", offset + position - 4);
        }
        var ids = new uint[count];
        for (int index = 0; index < count; index++) {
            ids[index] = OneNoteBinary.ReadUInt32(data, position);
            position += 4;
        }
        return new PackageCompactStream(ids, (header & 0x40000000U) != 0, (header & 0x80000000U) != 0);
    }

    private static void AddMappings(
        Dictionary<uint, OneNoteExtendedGuid> mappings,
        IReadOnlyList<uint> compactIds,
        IReadOnlyList<OneNoteExtendedGuid> extendedIds,
        long offset,
        string kind) {
        // A null reference (CompactID 0) may be written without an extended-GUID entry.
        if (compactIds.Count != extendedIds.Count) compactIds = compactIds.Where(compact => compact != 0).ToArray();
        if (compactIds.Count != extendedIds.Count) {
            throw OneNoteInput.Invalid("ONENOTE_PACKAGE_MAPPING_COUNT", "The " + kind + " CompactID and extended-GUID arrays have different counts.", offset);
        }
        for (int index = 0; index < compactIds.Count; index++) {
            uint compact = compactIds[index];
            OneNoteExtendedGuid extended = extendedIds[index];
            if (extended.Identifier == Guid.Empty && !IsNull(extended)) {
                throw OneNoteInput.Invalid("ONENOTE_PACKAGE_MAPPING", "A " + kind + " mapping contains an invalid extended GUID.", offset);
            }
            if (mappings.TryGetValue(compact, out OneNoteExtendedGuid? existing) && !existing.Equals(extended)) {
                throw OneNoteInput.Invalid("ONENOTE_PACKAGE_MAPPING", "A CompactID maps to multiple extended GUIDs.", offset);
            }
            // Package mappings are keyed by the complete CompactID, unlike desktop global-ID tables.
            mappings[compact] = extended;
        }
    }

    private static void ApplyFileDataProperties(OneNoteRevisionStoreObject record) {
        if (!record.Jcid.IsFileData || record.PropertySet == null) return;
        OneNotePropertyValue? guidProperty = record.PropertySet.Find(0x1C00343E);
        if (guidProperty?.Data is { Length: 16 } guidData) {
            byte[] bytes = guidData.ToBytes(16);
            record.FileDataReference = "<ifndf>" + new Guid(bytes).ToString("B");
        }
        OneNotePropertyValue? extensionProperty = record.PropertySet.Find(0x1C003424);
        if (extensionProperty?.Data is { Length: <= 4096 } extensionData) {
            byte[] bytes = extensionData.ToBytes(4096);
            if ((bytes.Length & 1) == 0) record.FileExtension = System.Text.Encoding.Unicode.GetString(bytes).TrimEnd('\0');
        }
    }

    private static bool TryParseFileDataGuid(string value, out Guid id) {
        string text = value.StartsWith("<ifndf>", StringComparison.OrdinalIgnoreCase) ? value.Substring(7) : value;
        return Guid.TryParse(text.Trim().TrimEnd('\0'), out id);
    }

    private static uint ToReferenceCount(ulong objectReferences, ulong cellReferences) {
        ulong total = objectReferences + cellReferences;
        return total > uint.MaxValue ? uint.MaxValue : (uint)total;
    }

    private sealed class PackageObjectDeclaration {
        internal PackageObjectDeclaration(OneNoteExtendedGuid objectId, OneNoteExtendedGuid? blobElementId, ulong partitionId, ulong? dataSize, ulong objectReferences, ulong cellReferences, long offset) {
            ObjectId = objectId; BlobElementId = blobElementId; PartitionId = partitionId; DataSize = dataSize;
            ObjectReferences = objectReferences; CellReferences = cellReferences; Offset = offset;
        }
        internal OneNoteExtendedGuid ObjectId { get; }
        internal OneNoteExtendedGuid? BlobElementId { get; }
        internal ulong PartitionId { get; }
        internal ulong? DataSize { get; }
        internal ulong ObjectReferences { get; }
        internal ulong CellReferences { get; }
        internal long Offset { get; }
    }

    private sealed class PackageObjectData {
        internal PackageObjectData(IReadOnlyList<OneNoteExtendedGuid> objectReferences, IReadOnlyList<FssHttpCellId> cellReferences, byte[]? data, OneNoteExtendedGuid? blobElementId) {
            ObjectReferences = objectReferences; CellReferences = cellReferences; Data = data; BlobElementId = blobElementId;
        }
        internal IReadOnlyList<OneNoteExtendedGuid> ObjectReferences { get; }
        internal IReadOnlyList<FssHttpCellId> CellReferences { get; }
        internal byte[]? Data { get; }
        internal OneNoteExtendedGuid? BlobElementId { get; }
    }

    private sealed class PackageObjectAccumulator {
        internal PackageObjectAccumulator(OneNoteExtendedGuid id, long offset) { Id = id; Offset = offset; }
        internal OneNoteExtendedGuid Id { get; }
        internal long Offset { get; }
        internal uint Jcid { get; set; }
        internal uint ReferenceCount { get; set; }
        internal byte[]? PropertyData { get; set; }
        internal IReadOnlyList<OneNoteExtendedGuid> ObjectReferences { get; set; } = Array.Empty<OneNoteExtendedGuid>();
        internal IReadOnlyList<FssHttpCellId> CellReferences { get; set; } = Array.Empty<FssHttpCellId>();
        internal OneNoteExtendedGuid? BlobElementId { get; set; }
    }

    private sealed class PackageDecodedObject {
        internal PackageDecodedObject(PackageObjectAccumulator source, OneNotePropertySet? propertySet) {
            Source = source;
            PropertySet = propertySet;
        }
        internal PackageObjectAccumulator Source { get; }
        internal OneNotePropertySet? PropertySet { get; }
    }

    private sealed class PackageCompactStream {
        internal static readonly PackageCompactStream Empty = new PackageCompactStream(Array.Empty<uint>(), false, true);
        internal PackageCompactStream(IReadOnlyList<uint> compactIds, bool extendedStreamsPresent, bool osidStreamNotPresent) {
            CompactIds = compactIds; ExtendedStreamsPresent = extendedStreamsPresent; OsidStreamNotPresent = osidStreamNotPresent;
        }
        internal IReadOnlyList<uint> CompactIds { get; }
        internal bool ExtendedStreamsPresent { get; }
        internal bool OsidStreamNotPresent { get; }
    }
}
