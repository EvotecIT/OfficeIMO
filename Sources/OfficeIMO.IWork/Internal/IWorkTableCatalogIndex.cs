using System.Globalization;

namespace OfficeIMO.IWork.Internal;

/// <summary>Indexes bounded physical catalog declarations before any consumer trusts keys or decodes values.</summary>
internal sealed class IWorkTableCatalogIndex {
    private readonly List<(uint Key, IWorkWireMessage Message, int Position)> _entries = new();
    private readonly HashSet<uint> _ambiguousKeys = new();
    private bool _unknownKeys;

    internal bool EnvelopeIsComplete { get; private set; }
    internal bool IsComplete { get; private set; }
    internal IReadOnlyList<(uint Key, IWorkWireMessage Message, int Position)> Entries => _entries;

    /// <summary>An unreadable key can conceal a duplicate; known duplicate keys remain unresolved even after later healthy entries.</summary>
    internal bool CanResolveKey(uint key) => !_unknownKeys && !_ambiguousKeys.Contains(key);

    internal static IWorkTableCatalogIndex Read(IWorkSourceDocument source, IWorkArchiveRecord list,
        IWorkProjectionBudget budget, IWorkSourceReferenceIssueCollector references, string catalogName, ulong expectedListKind) {
        var result = new IWorkTableCatalogIndex();
        int declaredEntries;
        int totalFields;
        int identifierFields;
        int metadataFields;
        int bncFields;
        try {
            declaredEntries = IWorkProtobuf.CountFields(list.Payload, 3,
                source.Options.MaxProtobufFieldCount, out totalFields);
            identifierFields = IWorkProtobuf.CountFields(list.Payload, 1, source.Options.MaxProtobufFieldCount);
            metadataFields = IWorkProtobuf.CountFields(list.Payload, 2, source.Options.MaxProtobufFieldCount);
            bncFields = IWorkProtobuf.CountFields(list.Payload, 5, source.Options.MaxProtobufFieldCount);
        } catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) {
            references.Declarations.Record(list, "$", null);
            return result;
        }
        if (metadataFields > 1 || bncFields > 1
            || totalFields - declaredEntries != identifierFields + metadataFields + bncFields) {
            references.Declarations.Record(list, "$", null, IWorkSourceDeclarationIssueKind.RejectedMessageSet);
            return result;
        }
        if (declaredEntries > budget.RemainingTableCatalogEntries) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.IWork, nameof(IWorkLoadOptions.MaxTableCatalogEntries), source.Options.MaxTableCatalogEntries,
                message: $"An iWork {catalogName} catalog exceeds the remaining table-catalog limit of {budget.RemainingTableCatalogEntries}.");
        }
        budget.AddTableCatalogEntries(declaredEntries);
        IWorkWireMessage message = source.Index.Message(list);
        // listType is required. A protobuf scalar default cannot establish its presence.
        if (identifierFields != 1 || message.HasUnexpectedWireKind(1, IWorkWireKind.Varint)
            || message.GetUnsigned(1) != expectedListKind) {
            references.Declarations.Record(list, "1", identifierFields,
                IWorkSourceDeclarationIssueKind.InvalidSelectionMetadata);
            return result;
        }
        // TableDataList's optional is_new_for_bnc marker is shared catalog metadata.
        // It is a Boolean, not another declaration or a segmented catalog.
        if (bncFields != 0 && (message.HasUnexpectedWireKind(5, IWorkWireKind.Varint)
                || message.GetUnsigned(5) is not { } bnc || bnc > 1)) {
            references.Declarations.Record(list, "5", bncFields, IWorkSourceDeclarationIssueKind.InvalidValue);
            return result;
        }
        result.EnvelopeIsComplete = result.IsComplete = true;
        var seen = new HashSet<uint>();
        int position = 0;
        foreach (IWorkWireValue value in message.EnumerateValues(3)) {
            source.CancellationToken.ThrowIfCancellationRequested();
            position++;
            IWorkWireMessage? entry = null;
            if (value.Kind == IWorkWireKind.Bytes && value.Bytes != null) {
                try { entry = message.ParseNestedMessage(value.Bytes); }
                catch (InvalidDataException exception) when (!IWorkProtobuf.IsLimitException(exception)) { }
            }
            if (entry == null) {
                result.IsComplete = false;
                result._unknownKeys = true;
                references.Declarations.Record(list, EntryPath(position), 1);
                continue;
            }
            ulong? key = entry.GetUnsigned(1);
            if (entry.FieldCount(1) != 1 || entry.HasUnexpectedWireKind(1, IWorkWireKind.Varint)
                || !key.HasValue || key.Value > uint.MaxValue) {
                result.IsComplete = false;
                result._unknownKeys = true;
                references.Declarations.Record(list, EntryPath(position) + "/1", entry.FieldCount(1),
                    IWorkSourceDeclarationIssueKind.InvalidSelectionMetadata);
                continue;
            }
            uint normalized = (uint)key.Value;
            if (!seen.Add(normalized)) {
                result.IsComplete = false;
                result._ambiguousKeys.Add(normalized);
                references.Declarations.Record(list, EntryPath(position) + "/1", 1,
                    IWorkSourceDeclarationIssueKind.InvalidSelectionMetadata);
            }
            // Keep readable occurrences so eager value readers still charge all decoding work.
            // Lazy rich-text consumers consult CanResolveKey before traversing any value.
            result._entries.Add((normalized, entry, position));
        }
        return result;
    }

    /// <summary>Both registry identifiers name TST.TableDataList; the selected store field determines its kind.</summary>
    internal static bool IsDataListType(uint type) => type is 6005 or 6201;

    internal static string EntryPath(int position) => "3[" + position.ToString(CultureInfo.InvariantCulture) + "]";
}
