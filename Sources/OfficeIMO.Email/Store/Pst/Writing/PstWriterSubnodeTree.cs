namespace OfficeIMO.Email.Store;

internal readonly struct PstWriterSubnode {
    internal PstWriterSubnode(uint nid, ulong dataBid, ulong subnodeBid = 0, long serializedDataLength = 0) {
        Nid = nid;
        DataBid = dataBid;
        SubnodeBid = subnodeBid;
        SerializedDataLength = serializedDataLength;
    }

    internal PstWriterSubnode(uint nid, PstWriterContextResult context)
        : this(nid, context.DataBid, context.SubnodeBid, context.SerializedDataLength) { }

    internal uint Nid { get; }
    internal ulong DataBid { get; }
    internal ulong SubnodeBid { get; }
    /// <summary>Bytes of the data and of everything below its subnodes, which PidTagMessageSize counts.</summary>
    internal long SerializedDataLength { get; }
}

internal static class PstWriterSubnodeTree {
    private const int MaximumBlockPayload = 8176;
    private const int HeaderSize = 8;
    private const int LeafEntrySize = 24;
    private const int IndexEntrySize = 16;
    private const int LeafCapacity = (MaximumBlockPayload - HeaderSize) / LeafEntrySize;
    private const int IndexCapacity = (MaximumBlockPayload - HeaderSize) / IndexEntrySize;

    internal static ulong Write(PstWriterFile file, IReadOnlyList<PstWriterSubnode> subnodes) {
        ArgumentNullException.ThrowIfNull(file);
        bool ascending = true;
        for (int index = 1; index < subnodes.Count && ascending; index++) {
            ascending = subnodes[index - 1].Nid < subnodes[index].Nid;
        }
        if (ascending) return WriteSorted(file, subnodes, subnodes.Count);
        PstWriterSubnode[] ordered = subnodes
            .GroupBy(item => item.Nid)
            .Select(group => group.Last())
            .OrderBy(item => item.Nid)
            .ToArray();
        return WriteSorted(file, ordered, ordered.Length);
    }

    internal static ulong WriteSorted(PstWriterFile file,
        IEnumerable<PstWriterSubnode> sortedSubnodes, int count) {
        ArgumentNullException.ThrowIfNull(file);
        if (count < 0) throw new ArgumentOutOfRangeException(nameof(count));
        if (count == 0) return 0;
        if (count > LeafCapacity * IndexCapacity) {
            throw new NotSupportedException("A PST subnode tree cannot exceed one index level.");
        }

        var level = new List<SubnodeBlockReference>();
        using (IEnumerator<PstWriterSubnode> values = sortedSubnodes.GetEnumerator()) {
            int remaining = count;
            while (remaining > 0) {
                int leafCount = Math.Min(LeafCapacity, remaining);
                var payload = new byte[HeaderSize + leafCount * LeafEntrySize];
                payload[0] = 0x02;
                payload[1] = 0x00;
                EmailBinary.WriteUInt16(payload, 2, leafCount);
                uint firstNid = 0;
                for (int index = 0; index < leafCount; index++) {
                    if (!values.MoveNext()) {
                        throw new InvalidDataException("The subnode source ended before its declared count.");
                    }
                    PstWriterSubnode subnode = values.Current;
                    if (index == 0) firstNid = subnode.Nid;
                    int entryOffset = HeaderSize + index * LeafEntrySize;
                    EmailBinary.WriteUInt32(payload, entryOffset, subnode.Nid);
                    EmailBinary.WriteUInt64(payload, entryOffset + 8, subnode.DataBid);
                    EmailBinary.WriteUInt64(payload, entryOffset + 16, subnode.SubnodeBid);
                    file.RecordSubnodeNid(subnode.Nid);
                    file.AddBlockReference(subnode.DataBid);
                    file.AddBlockReference(subnode.SubnodeBid);
                }
                level.Add(new SubnodeBlockReference(firstNid, file.WriteInternalBlock(payload)));
                remaining -= leafCount;
            }
            if (values.MoveNext()) {
                throw new InvalidDataException("The subnode source exceeded its declared count.");
            }
        }

        if (level.Count == 1) return level[0].Bid;

        var indexBlock = new byte[HeaderSize + level.Count * IndexEntrySize];
        indexBlock[0] = 0x02;
        indexBlock[1] = 0x01;
        EmailBinary.WriteUInt16(indexBlock, 2, level.Count);
        for (int index = 0; index < level.Count; index++) {
            SubnodeBlockReference child = level[index];
            int entryOffset = HeaderSize + index * IndexEntrySize;
            EmailBinary.WriteUInt32(indexBlock, entryOffset, child.FirstNid);
            EmailBinary.WriteUInt64(indexBlock, entryOffset + 8, child.Bid);
            file.AddBlockReference(child.Bid);
        }
        return file.WriteInternalBlock(indexBlock);
    }

    private readonly struct SubnodeBlockReference {
        internal SubnodeBlockReference(uint firstNid, ulong bid) {
            FirstNid = firstNid;
            Bid = bid;
        }

        internal uint FirstNid { get; }
        internal ulong Bid { get; }
    }
}
