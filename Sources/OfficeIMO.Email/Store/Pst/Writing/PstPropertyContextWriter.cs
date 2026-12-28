using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class PstWriterObjectReference {
    internal PstWriterObjectReference(uint nid, long size) {
        Nid = nid;
        Size = size;
    }

    internal uint Nid { get; }
    internal long Size { get; }
}

internal sealed class PstWriterValueReference {
    internal PstWriterValueReference(uint nid, ulong dataBid, long length) {
        Nid = nid;
        DataBid = dataBid;
        Length = length;
    }

    internal uint Nid { get; }
    internal ulong DataBid { get; }
    internal long Length { get; }
}

internal readonly struct PstWriterContextResult {
    internal PstWriterContextResult(ulong dataBid, ulong subnodeBid, long serializedDataLength) {
        DataBid = dataBid;
        SubnodeBid = subnodeBid;
        SerializedDataLength = serializedDataLength;
    }

    internal ulong DataBid { get; }
    internal ulong SubnodeBid { get; }
    internal long SerializedDataLength { get; }
}

internal static class PstPropertyContextWriter {
    internal static PstWriterContextResult Write(PstWriterFile file,
        IReadOnlyList<MapiProperty> properties, int codePage,
        IEnumerable<PstWriterSubnode>? additionalSubnodes,
        IReadOnlyDictionary<ushort, PstWriterValueReference>? valueReferences,
        IReadOnlyDictionary<ushort, PstWriterObjectReference>? objectReferences,
        Action<EmailDiagnostic>? reportDiagnostic, string location) =>
        WriteCore(file, properties, codePage, additionalSubnodes, valueReferences,
            objectReferences, reportDiagnostic, location, null);

    internal static PstWriterContextResult WriteWithCalculatedSize(PstWriterFile file,
        IReadOnlyList<MapiProperty> properties, int codePage,
        IEnumerable<PstWriterSubnode>? additionalSubnodes,
        IReadOnlyDictionary<ushort, PstWriterValueReference>? valueReferences,
        IReadOnlyDictionary<ushort, PstWriterObjectReference>? objectReferences,
        Action<EmailDiagnostic>? reportDiagnostic, string location,
        MapiPropertyKey<int> sizeProperty) =>
        WriteCore(file, properties, codePage, additionalSubnodes, valueReferences,
            objectReferences, reportDiagnostic, location,
            sizeProperty?.GetStandardPropertyId() ?? throw new ArgumentNullException(nameof(sizeProperty)));

    private static PstWriterContextResult WriteCore(PstWriterFile file,
        IReadOnlyList<MapiProperty> properties, int codePage,
        IEnumerable<PstWriterSubnode>? additionalSubnodes,
        IReadOnlyDictionary<ushort, PstWriterValueReference>? valueReferences,
        IReadOnlyDictionary<ushort, PstWriterObjectReference>? objectReferences,
        Action<EmailDiagnostic>? reportDiagnostic, string location,
        ushort? calculatedSizePropertyId) {
        ArgumentNullException.ThrowIfNull(file);
        ArgumentNullException.ThrowIfNull(properties);

        var candidates = new List<EncodedProperty>(properties.Count);
        foreach (MapiProperty property in MapiPropertySelection.LastByPropertyId(properties)) {
            try {
                if (valueReferences != null && valueReferences.TryGetValue(
                    property.PropertyId, out PstWriterValueReference? valueReference)) {
                    candidates.Add(new EncodedProperty(property.PropertyId,
                        property.PropertyType, valueReference.Nid, isExternalReference: true));
                } else if (property.PropertyType == MapiPropertyType.Object) {
                    if (objectReferences != null && objectReferences.TryGetValue(
                        property.PropertyId, out PstWriterObjectReference? reference)) {
                        var descriptor = new byte[8];
                        EmailBinary.WriteUInt32(descriptor, 0, reference.Nid);
                        EmailBinary.WriteUInt32(descriptor, 4, checked((uint)Math.Min(reference.Size, uint.MaxValue)));
                        candidates.Add(new EncodedProperty(property.PropertyId,
                            property.PropertyType, descriptor, isObjectDescriptor: true));
                    } else {
                        Report(reportDiagnostic, "EMAIL_STORE_PST_WRITE_OBJECT_OMITTED",
                            "An object property without a corresponding embedded subnode was omitted.",
                            OfficeDiagnosticSeverity.Warning, location);
                    }
                } else if (PstPropertyValueWriter.IsInline(property.PropertyType)) {
                    candidates.Add(new EncodedProperty(property.PropertyId,
                        property.PropertyType, PstPropertyValueWriter.EncodeInline(property)));
                } else {
                    candidates.Add(new EncodedProperty(property.PropertyId,
                        property.PropertyType,
                        PstPropertyValueWriter.EncodeVariable(property, codePage)));
                }
            } catch (Exception exception) when (exception is ArgumentException ||
                exception is InvalidCastException || exception is FormatException ||
                exception is OverflowException || exception is NotSupportedException) {
                Report(reportDiagnostic, "EMAIL_STORE_PST_WRITE_PROPERTY_OMITTED",
                    string.Concat("Property 0x", property.PropertyTag.ToString("X8", CultureInfo.InvariantCulture),
                        " was omitted: ", exception.Message),
                    OfficeDiagnosticSeverity.Warning, location);
            }
        }

        bool hasSubnodeValues = false;
        foreach (EncodedProperty candidate in candidates) {
            if (candidate.Bytes == null || candidate.IsObjectDescriptor ||
                candidate.Bytes.Length <= PstWriterHeap.MaximumAllocationBytes) continue;
            candidate.UseSubnode = true;
            hasSubnodeValues = true;
        }
        var subnodes = additionalSubnodes == null
            ? new List<PstWriterSubnode>()
            : new List<PstWriterSubnode>(additionalSubnodes);
        if (valueReferences != null) {
            foreach (PstWriterValueReference reference in valueReferences.Values) {
                subnodes.Add(new PstWriterSubnode(reference.Nid, reference.DataBid, serializedDataLength: reference.Length));
            }
        }
        if (hasSubnodeValues) {
            uint localIndex = NextLocalIndex(subnodes);
            foreach (EncodedProperty candidate in candidates) {
                if (candidate.UseSubnode) candidate.SubnodeNid = checked((localIndex++ << 5) | 0x1FU);
            }
        }
        PstWriterHeap heap = FillHeap(candidates, out uint headerHid, out byte[] records);
        long serializedDataLength = heap.SerializedLength;
        foreach (EncodedProperty candidate in candidates) {
            if (candidate.UseSubnode) serializedDataLength = checked(serializedDataLength + candidate.Bytes!.LongLength);
        }
        foreach (PstWriterSubnode subnode in subnodes) {
            serializedDataLength = checked(serializedDataLength + subnode.SerializedDataLength);
        }
        if (calculatedSizePropertyId.HasValue) {
            EncodedProperty size = candidates.Single(item =>
                item.PropertyId == calculatedSizePropertyId.Value &&
                item.PropertyType == MapiPropertyType.Integer32 && item.IsInline);
            size.InlineValue = checked((uint)Math.Min(serializedDataLength, int.MaxValue));
            // The value is stored inline, so the heap keeps the length that was counted.
            if (records.Length <= PstWriterHeap.MaximumAllocationBytes) {
                EmailBinary.WriteUInt32(records, candidates.IndexOf(size) * 8 + 4, size.InlineValue);
            } else {
                heap = FillHeap(candidates, out headerHid, out _);
            }
        }
        foreach (EncodedProperty candidate in candidates) {
            if (candidate.UseSubnode) {
                subnodes.Add(new PstWriterSubnode(candidate.SubnodeNid, file.WriteDataTree(candidate.Bytes!)));
            }
        }
        ulong dataBid = heap.Write(file, headerHid);
        ulong subnodeBid = PstWriterSubnodeTree.Write(file, subnodes);
        return new PstWriterContextResult(dataBid, subnodeBid, serializedDataLength);
    }

    private static PstWriterHeap FillHeap(List<EncodedProperty> candidates, out uint headerHid, out byte[] records) {
        var heap = new PstWriterHeap(0xBC);
        var bthHeader = new byte[8];
        headerHid = heap.Add(bthHeader);
        records = new byte[candidates.Count * 8];
        for (int index = 0; index < candidates.Count; index++) {
            EncodedProperty candidate = candidates[index];
            uint rawValue;
            if (candidate.IsExternalReference || candidate.IsInline) rawValue = candidate.InlineValue;
            else if (candidate.Bytes == null || candidate.Bytes.Length == 0) rawValue = 0;
            else if (candidate.UseSubnode) rawValue = candidate.SubnodeNid;
            else rawValue = heap.Add(candidate.Bytes);
            int recordOffset = index * 8;
            EmailBinary.WriteUInt16(records, recordOffset, candidate.PropertyId);
            EmailBinary.WriteUInt16(records, recordOffset + 2, (ushort)candidate.PropertyType);
            EmailBinary.WriteUInt32(records, recordOffset + 4, rawValue);
        }
        PstWriterBth.Complete(heap, bthHeader, 2, 6, records);
        return heap;
    }

    private static uint NextLocalIndex(IEnumerable<PstWriterSubnode> subnodes) {
        uint maximum = 0x10;
        foreach (PstWriterSubnode subnode in subnodes) maximum = Math.Max(maximum, subnode.Nid >> 5);
        return checked(maximum + 1);
    }

    private static void Report(Action<EmailDiagnostic>? callback, string code,
        string message, OfficeDiagnosticSeverity severity, string location) =>
        callback?.Invoke(EmailDiagnostic.ForStore(code, message, severity, location));

    private sealed class EncodedProperty {
        internal EncodedProperty(ushort propertyId, MapiPropertyType propertyType, uint inlineValue,
            bool isExternalReference = false) {
            PropertyId = propertyId;
            PropertyType = propertyType;
            InlineValue = inlineValue;
            IsInline = !isExternalReference;
            IsExternalReference = isExternalReference;
        }

        internal EncodedProperty(ushort propertyId, MapiPropertyType propertyType, byte[] bytes,
            bool isObjectDescriptor = false) {
            PropertyId = propertyId;
            PropertyType = propertyType;
            Bytes = bytes;
            IsObjectDescriptor = isObjectDescriptor;
        }

        internal ushort PropertyId { get; }
        internal MapiPropertyType PropertyType { get; }
        internal uint InlineValue { get; set; }
        internal bool IsInline { get; }
        internal bool IsExternalReference { get; }
        internal byte[]? Bytes { get; }
        internal bool IsObjectDescriptor { get; }
        internal bool UseSubnode { get; set; }
        internal uint SubnodeNid { get; set; }
    }
}
