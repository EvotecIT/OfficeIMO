using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork;

internal static partial class IWorkKeynoteReader {
    private const int LayoutLayeringField = 41;

    private static IReadOnlyList<IWorkArchiveRecord> ReadLayoutDrawables(IWorkDocument source,
        IWorkArchiveRecord slide, IWorkWireMessage slideMessage, IWorkArchiveRecord layout,
        IWorkProjectionBudget budget, IWorkSourceReferenceIssueCollector references,
        IWorkDiagnosticList diagnostics, IWorkOmittedSourceUnits omittedUnits,
        out HashSet<ulong> layoutObjectIds, HashSet<ulong> incompleteLayoutOwners, ref bool complete) {
        var ownedIds = new HashSet<ulong>();
        layoutObjectIds = ownedIds;
        IWorkWireMessage message = source.Index.Message(layout);
        if (message.HasField(17)) {
            references.Declarations.Record(layout, "17", message.FieldCount(17), IWorkSourceDeclarationIssueKind.UnsupportedField);
            MarkLayoutIncomplete(layout, "A selected Keynote layout inherits another layout.",
                diagnostics, incompleteLayoutOwners, ref complete);
        }
        if (!message.HasField(7) && !message.HasField(42)) return Array.Empty<IWorkArchiveRecord>();

        budget.AddDrawableReferences(message.FieldCount(7));
        budget.AddDrawableReferences(message.FieldCount(42));
        IReadOnlyList<IWorkArchiveRecord> owned = references.ReadAll(layout, message, 7, out int unresolvedOwned);
        IReadOnlyList<IWorkArchiveRecord> order = references.ReadAll(layout, message, 42, out int unresolvedOrder);
        HashSet<ulong> placeholders = ReadLayoutPlaceholders(source, layout, message, budget, references, out bool rolesComplete);
        var ownedLayer = owned.Where(record => !placeholders.Contains(record.Identifier)).ToArray();
        var orderedLayer = order.Where(record => !placeholders.Contains(record.Identifier)).ToArray();
        ownedIds.UnionWith(ownedLayer.Select(record => record.Identifier));
        var orderedIds = new HashSet<ulong>(orderedLayer.Select(record => record.Identifier));
        bool hasExplicitOrder = message.HasField(42);
        bool orderComplete = hasExplicitOrder ? ownedIds.SetEquals(orderedIds) : ownedIds.Count <= 1;
        bool hasDuplicates = ownedLayer.Length != ownedIds.Count || orderedLayer.Length != orderedIds.Count;
        if (hasDuplicates || !orderComplete) {
            int field = ownedLayer.Length != ownedIds.Count ? 7 : 42;
            references.Declarations.Record(layout, field.ToString(System.Globalization.CultureInfo.InvariantCulture),
                message.FieldCount(field), IWorkSourceDeclarationIssueKind.InvalidSelectionMetadata);
        }
        if (!rolesComplete || unresolvedOwned != 0 || unresolvedOrder != 0 || hasDuplicates || !orderComplete) {
            MarkLayoutIncomplete(layout, "A selected Keynote layout has unresolved drawable ownership, visibility or stacking.",
                diagnostics, incompleteLayoutOwners, ref complete);
            foreach (IWorkArchiveRecord drawable in ownedLayer) omittedUnits.Add(new IWorkObjectIdentity(drawable));
            return Array.Empty<IWorkArchiveRecord>();
        }

        if (ownedLayer.Length == 0) return Array.Empty<IWorkArchiveRecord>();
        if (!HasDefaultLayering(slideMessage) || !HasDefaultLayering(message)) {
            bool inheritedLayering = HasDefaultLayering(slideMessage);
            IWorkArchiveRecord owner = inheritedLayering ? layout : slide;
            IWorkWireMessage declaration = inheritedLayering ? message : slideMessage;
            references.Declarations.Record(owner, "41", declaration.FieldCount(LayoutLayeringField),
                IWorkSourceDeclarationIssueKind.UnsupportedField);
            foreach (IWorkArchiveRecord drawable in ownedLayer) omittedUnits.Add(new IWorkObjectIdentity(drawable));
            MarkLayoutIncomplete(owner, "A selected Keynote layout allows unqualified interleaving with slide objects.",
                diagnostics, incompleteLayoutOwners, ref complete);
            return Array.Empty<IWorkArchiveRecord>();
        }

        // Keynote paints ordinary layout objects behind local objects when layering is disabled.
        // A single owned object needs no z-order declaration.
        return hasExplicitOrder ? orderedLayer : ownedLayer;
    }

    private static HashSet<ulong> ReadLayoutPlaceholders(IWorkDocument source, IWorkArchiveRecord layout,
        IWorkWireMessage message, IWorkProjectionBudget budget, IWorkSourceReferenceIssueCollector references, out bool complete) {
        var placeholders = new HashSet<ulong>();
        complete = true;
        // Layout title, body, slide number, and object placeholders are roles, not background objects.
        foreach (int field in new[] { 5, 6, 20, 30 }) {
            if (!message.HasField(field)) continue;
            IWorkWireMessage? reference = IWorkObjectIndex.TryGetMessage(message, field);
            if (ReferenceIdentifier(reference) is ulong identifier
                && source.Index.Find(identifier)?.MessageType == PlaceholderArchive) {
                placeholders.Add(identifier);
            } else {
                references.Declarations.Record(layout, field.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    message.FieldCount(field), IWorkSourceDeclarationIssueKind.InvalidSelectionMetadata);
                complete = false;
            }
        }

        IWorkWireMessage? instructionalText = IWorkObjectIndex.TryGetMessage(message, 45, out bool malformed);
        if (instructionalText != null && instructionalText.TotalFieldCount == instructionalText.FieldCount(1)) {
            budget.AddDrawableReferences(instructionalText.FieldCount(1));
            IReadOnlyList<IWorkWireMessage> entries = IWorkObjectIndex.TryGetMessages(instructionalText, 1, out malformed);
            foreach (IWorkWireMessage entry in entries) {
                source.CancellationToken.ThrowIfCancellationRequested();
                if (entry.TotalFieldCount == 2 && entry.FieldCount(2) == 1 && entry.HasBytes(2)
                    && ReferenceIdentifier(IWorkObjectIndex.TryGetMessage(entry, 1)) is ulong identifier
                    && source.Index.Find(identifier)?.MessageType is PlaceholderArchive or TextShapeArchive) {
                    placeholders.Add(identifier);
                } else {
                    malformed = true;
                }
            }
        } else if (message.HasField(45)) {
            malformed = true;
        }
        if (malformed) references.Declarations.Record(layout, "45", message.FieldCount(45));
        complete &= !malformed;
        return placeholders;
    }

    private static ulong? ReferenceIdentifier(IWorkWireMessage? reference) =>
        reference is { TotalFieldCount: 1 } && reference.GetUnsigned(1) is ulong identifier && identifier > 0
            ? identifier : null;

    private static bool HasDefaultLayering(IWorkWireMessage message) =>
        message.FieldCount(LayoutLayeringField) <= 1
        && !message.HasUnexpectedWireKind(LayoutLayeringField, IWorkWireKind.Varint)
        && message.GetUnsigned(LayoutLayeringField).GetValueOrDefault() == 0;

    private static bool IsStaticLayoutDrawable(IWorkObjectIndex index, IWorkArchiveRecord layout,
        IWorkArchiveRecord record) =>
        record.MessageType is 3005 or TextShapeArchive
        && IWorkDrawingReader.DrawableMessage(index, record, out bool complete) is { } drawable
        && complete && ReferenceIdentifier(IWorkObjectIndex.TryGetMessage(drawable, 2)) == layout.Identifier
        && (record.MessageType != TextShapeArchive || IsPlainLayoutTextBox(index, record, drawable));

    private static void MarkLayoutIncomplete(IWorkArchiveRecord owner, string message,
        IWorkDiagnosticList diagnostics, HashSet<ulong> incompleteLayoutOwners, ref bool complete) {
        complete = false;
        if (!incompleteLayoutOwners.Add(owner.Identifier)) return;
        diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
            "IWORK_KEYNOTE_LAYOUT_DRAWABLE_UNSUPPORTED", message, owner.EntryPath, owner.Identifier,
            lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission));
    }
}
