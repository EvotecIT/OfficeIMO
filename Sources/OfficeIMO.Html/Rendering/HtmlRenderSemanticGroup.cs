using System.Collections.ObjectModel;

namespace OfficeIMO.Html;

/// <summary>Semantic roles retained independently from paint operations.</summary>
public enum HtmlRenderSemanticGroupRole {
    /// <summary>Document section or landmark.</summary>
    Section,
    /// <summary>Generic semantic division.</summary>
    Division,
    /// <summary>Paragraph containing one or more text fragments.</summary>
    Paragraph,
    /// <summary>Level-one heading containing one or more text fragments.</summary>
    Heading1,
    /// <summary>Level-two heading containing one or more text fragments.</summary>
    Heading2,
    /// <summary>Level-three heading containing one or more text fragments.</summary>
    Heading3,
    /// <summary>Level-four heading containing one or more text fragments.</summary>
    Heading4,
    /// <summary>Level-five heading containing one or more text fragments.</summary>
    Heading5,
    /// <summary>Level-six heading containing one or more text fragments.</summary>
    Heading6,
    /// <summary>List container.</summary>
    List,
    /// <summary>One list item.</summary>
    ListItem,
    /// <summary>List marker or label.</summary>
    ListLabel,
    /// <summary>List item body.</summary>
    ListBody,
    /// <summary>Table container.</summary>
    Table,
    /// <summary>Table row.</summary>
    TableRow,
    /// <summary>Table header cell.</summary>
    TableHeaderCell,
    /// <summary>Table data cell.</summary>
    TableCell,
    /// <summary>Table or figure caption.</summary>
    Caption,
    /// <summary>Decorative content intentionally excluded from tagged-PDF structure.</summary>
    Artifact,
    /// <summary>Footnote content associated with a call in the document body.</summary>
    Footnote,
    /// <summary>Mathematical expression with an accessible description.</summary>
    Formula
}

/// <summary>Resolved scope of a semantic HTML table header.</summary>
public enum HtmlRenderTableHeaderScope {
    /// <summary>Header applies to its row or row group.</summary>
    Row,
    /// <summary>Header applies to its column or column group.</summary>
    Column,
    /// <summary>Header applies to both axes.</summary>
    Both
}

/// <summary>Kind of table row group that owns a row.</summary>
internal enum HtmlRenderTableRowGroupKind {
    Head,
    Body,
    Foot
}

/// <summary>The thead, tbody or tfoot that owns a semantic table row, identified across page fragments.</summary>
internal sealed class HtmlRenderTableRowGroup {
    internal HtmlRenderTableRowGroup(HtmlRenderTableRowGroupKind kind, string structureElementKey, int? sourceOrder) {
        Kind = kind;
        StructureElementKey = structureElementKey;
        // Head, body and foot groups keep that order; groups of one kind follow the source.
        LogicalOrder = ((long)kind << 32) + Math.Max(0, sourceOrder ?? 0);
    }

    internal HtmlRenderTableRowGroupKind Kind { get; }

    internal string StructureElementKey { get; }

    /// <summary>Order among the table's row groups, independent of the page on which each group first appears.</summary>
    internal long LogicalOrder { get; }
}

/// <summary>Paint-neutral semantic group retained by the shared HTML render model.</summary>
public sealed class HtmlRenderSemanticGroup : HtmlRenderVisual {
    private ReadOnlyCollection<HtmlRenderVisual>? _visuals;
    // A translated group keeps its source children and the steps still to apply, and copies
    // them on first read. Repeated positioning of a subtree then copies each child once.
    private PendingVisuals? _pending;

    internal HtmlRenderSemanticGroup(
        HtmlRenderSemanticGroupRole role,
        double x,
        double y,
        double width,
        double height,
        IEnumerable<HtmlRenderVisual> visuals,
        int paintOrder,
        string? source,
        int columnSpan = 1,
        int rowSpan = 1,
        HtmlRenderTableHeaderScope? headerScope = null,
        double? layoutY = null,
        string? structureElementKey = null,
        double? layoutHeight = null,
        string? altText = null,
        HtmlMathMlSource? mathMlSource = null,
        int? logicalOrder = null, string? listStyleType = null,
        HtmlRenderTableRowGroup? tableRowGroup = null)
        : base(HtmlRenderVisualKind.SemanticGroup, x, y, width, height, paintOrder, null, source, layoutY, layoutHeight, allowZeroWidth: true) {
        _semantics = new Semantics(role, columnSpan, rowSpan, headerScope, structureElementKey, altText, mathMlSource,
            logicalOrder, listStyleType, tableRowGroup);
        _visuals = OrderVisuals(visuals);
    }

    // A copy that keeps the semantics of its source and only changes geometry, order or children.
    private HtmlRenderSemanticGroup(HtmlRenderSemanticGroup source, double x, double y, double layoutY, int paintOrder,
        PendingVisuals? pending, ReadOnlyCollection<HtmlRenderVisual>? visuals)
        : base(HtmlRenderVisualKind.SemanticGroup, x, y, source.Width, source.Height, paintOrder, null, source.Source,
            layoutY, source.LayoutHeight, allowZeroWidth: true) {
        _semantics = source._semantics;
        _pending = pending;
        _visuals = visuals;
    }

    // Placement copies a group several times, so copies share what never changes.
    private readonly Semantics _semantics;

    private sealed record Semantics(
        HtmlRenderSemanticGroupRole Role,
        int ColumnSpan,
        int RowSpan,
        HtmlRenderTableHeaderScope? HeaderScope,
        string? StructureElementKey,
        string? AltText,
        HtmlMathMlSource? MathMlSource,
        int? LogicalOrder,
        string? ListStyleType,
        HtmlRenderTableRowGroup? TableRowGroup,
        // Stands for the key of an element without holding its text.
        int? ElementId = null);

    /// <summary>Semantic role of this group.</summary>
    public HtmlRenderSemanticGroupRole Role => _semantics.Role;

    /// <summary>Accessible description retained across paint transforms and page fragments.</summary>
    public string? AltText => _semantics.AltText;

    /// <summary>Computed CSS marker style for a List semantic group.</summary>
    public string? ListStyleType => _semantics.ListStyleType;

    /// <summary>Recoverable formula source retained across paint transforms and page fragments, or null for other content.</summary>
    public HtmlMathMlSource? MathMlSource => _semantics.MathMlSource;

    internal string? StructureElementKey => _semantics.ElementId is int element ? ElementKey(element) : _semantics.StructureElementKey;

    private const string ElementKeyPrefix = "html-element:";

    /// <summary>The structure key of a source element.</summary>
    internal static string ElementKey(int elementId) =>
        ElementKeyPrefix + elementId.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>Sibling source order, independent of fragment arrival and CSS paint order.</summary>
    internal int? LogicalOrder => _semantics.LogicalOrder;

    /// <summary>Row group (thead, tbody or tfoot) that owns a table row, or null for other groups.</summary>
    internal HtmlRenderTableRowGroup? TableRowGroup => _semantics.TableRowGroup;

    /// <summary>Table column span, or one for non-cell groups.</summary>
    public int ColumnSpan => _semantics.ColumnSpan;

    /// <summary>Table row span, or one for non-cell groups.</summary>
    public int RowSpan => _semantics.RowSpan;

    /// <summary>Resolved table-header scope, or null for non-header groups.</summary>
    public HtmlRenderTableHeaderScope? HeaderScope => _semantics.HeaderScope;

    internal static bool IsTextContentRole(HtmlRenderSemanticGroupRole role) =>
        role is HtmlRenderSemanticGroupRole.Paragraph
            or HtmlRenderSemanticGroupRole.Heading1 or HtmlRenderSemanticGroupRole.Heading2
            or HtmlRenderSemanticGroupRole.Heading3 or HtmlRenderSemanticGroupRole.Heading4
            or HtmlRenderSemanticGroupRole.Heading5 or HtmlRenderSemanticGroupRole.Heading6;

    /// <summary>Ordered child visuals.</summary>
    public IReadOnlyList<HtmlRenderVisual> Visuals => Volatile.Read(ref _visuals) ?? MaterializeVisuals();

    internal bool HasPendingTranslation => Volatile.Read(ref _pending) is { Offsets.Length: > 0 };

    /// <summary>
    /// Children for queries about translation-invariant state such as paint phase, stacking
    /// contexts and out-of-flow marks. Unlike <see cref="Visuals"/>, it does not copy a pending
    /// translation, so positions and paint order of the returned visuals may be stale.
    /// </summary>
    internal IReadOnlyList<HtmlRenderVisual> InvariantVisuals =>
        Volatile.Read(ref _pending) is { } pending
            ? (pending.Source as HtmlRenderPackedVisuals)?.ToArray() ?? pending.Source
            : Volatile.Read(ref _visuals) ?? Visuals;

    /// <summary>Reads the untranslated children and the steps a read of <see cref="Visuals"/> would apply.</summary>
    internal bool TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets) {
        PendingVisuals? pending = Volatile.Read(ref _pending);
        // A packed row is built once here instead of once for every child the caller reads.
        source = (pending?.Source as HtmlRenderPackedVisuals)?.ToArray() ?? pending?.Source!;
        offsets = pending?.Offsets!;
        return pending != null;
    }

    /// <summary>
    /// A copy of this group whose children are <paramref name="sourceChildren"/> moved by <paramref name="offsets"/>
    /// and numbered by position when read. The caller passes a list it no longer changes.
    /// </summary>
    internal HtmlRenderSemanticGroup WithPendingChildren(IReadOnlyList<HtmlRenderVisual> sourceChildren, HtmlRenderOffset[] offsets) =>
        new(this, X, Y, LayoutY, PaintOrder, new PendingVisuals(sourceChildren, offsets), visuals: null);

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        TranslateThroughCore(new[] { new HtmlRenderOffset(offsetX, offsetY, paintOnly: false) }, paintOrder);

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        TranslateThroughCore(new[] { new HtmlRenderOffset(offsetX, offsetY, paintOnly: true) }, paintOrder);

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) =>
        CopyStackingContextTo(TranslateThroughCore(offsets, paintOrder));

    private HtmlRenderSemanticGroup TranslateThroughCore(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        foreach (HtmlRenderOffset offset in offsets) {
            x += offset.X;
            y += offset.Y;
            if (!offset.PaintOnly) layoutY += offset.Y;
        }
        // Materialization publishes the children before it clears the pending steps.
        PendingVisuals pending = Volatile.Read(ref _pending) is { } own
            ? new PendingVisuals(own.Source, HtmlRenderOffset.Append(own.Offsets, offsets))
            : new PendingVisuals(Volatile.Read(ref _visuals)!, offsets);
        return new HtmlRenderSemanticGroup(this, x, y, layoutY, paintOrder, pending, visuals: null);
    }

    private ReadOnlyCollection<HtmlRenderVisual> MaterializeVisuals() {
        PendingVisuals? pending = Volatile.Read(ref _pending);
        if (pending == null) return Volatile.Read(ref _visuals)!;
        ReadOnlyCollection<HtmlRenderVisual> result = new(BuildVisuals(pending));
        // A packed row stays packed: keeping what one reader built would undo the packing.
        if (pending.Source is HtmlRenderPackedVisuals) return result;
        return Publish(result);
    }

    private ReadOnlyCollection<HtmlRenderVisual> Publish(ReadOnlyCollection<HtmlRenderVisual> built) {
        ReadOnlyCollection<HtmlRenderVisual> published = Interlocked.CompareExchange(ref _visuals, built, null) ?? built;
        Volatile.Write(ref _pending, null);
        return published;
    }

    private static HtmlRenderVisual[] BuildVisuals(PendingVisuals pending) {
        HtmlRenderVisual[]? packed = (pending.Source as HtmlRenderPackedVisuals)?.ToArray();
        if (packed != null && (pending.Offsets.Length == 0 || ReferenceEquals(pending.Offsets, NoMove))) return packed;
        var translated = new HtmlRenderVisual[pending.Source.Count];
        for (int index = 0; index < translated.Length; index++) {
            HtmlRenderVisual source = packed?[index] ?? pending.Source[index];
            translated[index] = pending.Offsets.Length == 1
                ? pending.Offsets[0].Apply(source, index)
                : source.TranslateThrough(pending.Offsets, index);
        }
        return translated;
    }

    /// <summary>Whether the children are packed, so that every read builds them again and nothing recorded on them would last.</summary>
    internal bool HoldsPackedVisuals => Volatile.Read(ref _pending)?.Source is HtmlRenderPackedVisuals;

    // A pending translation numbers the children by position. Packed children that are numbered so already take this
    // step, which changes nothing; others have no step at all until the group moves.
    private static readonly HtmlRenderOffset[] NoMove = { new HtmlRenderOffset(0D, 0D, paintOnly: false) };

    /// <summary>This group with its children packed, or this group itself when they have to stay as they are.</summary>
    internal HtmlRenderSemanticGroup Pack(HtmlRenderPackedVisuals.Writer writer) =>
        HoldsPackedVisuals || writer.TryPack(Visuals) is not { } packed ? this
            : CopyStackingContextTo(new HtmlRenderSemanticGroup(this, X, Y, LayoutY, PaintOrder,
                new PendingVisuals(packed, HasIndexedPaintOrder(this) ? NoMove : Array.Empty<HtmlRenderOffset>()), visuals: null));

    /// <summary>A copy of a packed group with built children, and the writer that packs groups made from it.</summary>
    internal HtmlRenderSemanticGroup Unpack(out HtmlRenderPackedVisuals.Writer writer) {
        PendingVisuals pending = Volatile.Read(ref _pending)!;
        writer = ((HtmlRenderPackedVisuals)pending.Source).Packer;
        return CopyStackingContextTo(new HtmlRenderSemanticGroup(this, X, Y, LayoutY, PaintOrder, pending: null, new(BuildVisuals(pending))));
    }

    /// <summary>Keeps the children that a packed group builds until they are released again.</summary>
    internal void HoldVisuals(bool hold) =>
        Volatile.Write(ref _visuals, hold && Volatile.Read(ref _pending) is { } pending ? new(BuildVisuals(pending)) : null);

    /// <summary>Puts single lines in the place of a table's grid until they are released again.</summary>
    internal void HoldBorderLines(bool hold) {
        IReadOnlyList<HtmlRenderVisual> visuals = Visuals;
        if (!hold) {
            if (visuals is ExpandedVisuals held) Volatile.Write(ref _visuals, held.Original);
        } else if (HtmlRenderBorderLines.Expand(visuals) is var expanded && !ReferenceEquals(expanded, visuals)) {
            Volatile.Write(ref _visuals, new ExpandedVisuals(expanded.ToArray(), (ReadOnlyCollection<HtmlRenderVisual>)visuals));
        }
    }

    private sealed class ExpandedVisuals : ReadOnlyCollection<HtmlRenderVisual> {
        internal ExpandedVisuals(HtmlRenderVisual[] expanded, ReadOnlyCollection<HtmlRenderVisual> original) : base(expanded) => Original = original;
        internal ReadOnlyCollection<HtmlRenderVisual> Original { get; }
    }

    /// <summary>Keeps the children for a caller that is about to record something on them.</summary>
    internal void KeepVisuals() {
        if (Volatile.Read(ref _pending) is { Source: HtmlRenderPackedVisuals } pending) Publish(new(BuildVisuals(pending)));
    }

    internal override bool TryPack(HtmlRenderPackedVisuals.Writer writer) {
        PackCommon(writer);
        Semantics semantics = _semantics;
        int? element = semantics.ElementId ?? ReadElementId(semantics.StructureElementKey);
        if (element.HasValue || semantics.LogicalOrder.HasValue)
            semantics = semantics with { StructureElementKey = element.HasValue ? null : semantics.StructureElementKey, ElementId = null, LogicalOrder = null };
        writer.Structure(NullableFlag(element, 1) | NullableFlag(_semantics.LogicalOrder, 2));
        if (element is int elementId) writer.Id(elementId);
        if (_semantics.LogicalOrder is int order) writer.Id(order);
        writer.Object(writer.Shared(semantics));
        IReadOnlyList<HtmlRenderVisual> children = Visuals;
        writer.Structure(children.Count);
        for (int index = 0; index < children.Count; index++) if (!children[index].TryPack(writer)) return false;
        return true;
    }

    internal HtmlRenderSemanticGroup(HtmlRenderPackedVisuals.Reader reader) : base(HtmlRenderVisualKind.SemanticGroup, reader) {
        int state = reader.Structure();
        int? element = (state & 1) != 0 ? reader.Id() : null;
        int? order = (state & 2) != 0 ? reader.Id() : null;
        var semantics = (Semantics)reader.Object()!;
        _semantics = state == 0 ? semantics : semantics with { ElementId = element, LogicalOrder = order };
        var children = new HtmlRenderVisual[reader.Structure()];
        for (int index = 0; index < children.Length; index++) children[index] = UnpackNext(reader);
        _visuals = new(children);
    }

    /// <summary>The element id of a key that <see cref="ElementKey"/> writes the same way again.</summary>
    private static int? ReadElementId(string? key) {
        if (key == null || !key.StartsWith(ElementKeyPrefix, StringComparison.Ordinal)
            || key.Length == ElementKeyPrefix.Length || key.Length > ElementKeyPrefix.Length + 9 || key[ElementKeyPrefix.Length] == '0') return null;
        int element = 0;
        for (int index = ElementKeyPrefix.Length; index < key.Length; index++) {
            if (key[index] is < '0' or > '9') return null;
            element = element * 10 + (key[index] - '0');
        }
        return element;
    }

    private sealed class PendingVisuals {
        internal PendingVisuals(IReadOnlyList<HtmlRenderVisual> source, HtmlRenderOffset[] offsets) {
            Source = source;
            Offsets = offsets;
        }

        internal IReadOnlyList<HtmlRenderVisual> Source { get; }
        internal HtmlRenderOffset[] Offsets { get; }
    }

    internal HtmlRenderVisual ProjectPaint(IEnumerable<HtmlRenderVisual> visuals, double offsetX, double offsetY, int paintOrder) {
        if (offsetX == 0D && offsetY == 0D && paintOrder == PaintOrder
            && Volatile.Read(ref _pending) == null
            && Volatile.Read(ref _visuals) is { } ownVisuals
            && ReferenceEquals(visuals, ownVisuals)) {
            // Membership is private and immutable; internal paint-order changes still require the ordinary sort.
            if (IsInPaintOrder(ownVisuals)) return new HtmlRenderSemanticGroup(this, X, Y, LayoutY, paintOrder, pending: null, ownVisuals);
        }
        return new HtmlRenderSemanticGroup(this, X + offsetX, Y + offsetY, LayoutY, paintOrder, pending: null, OrderVisuals(visuals));
    }

    /// <summary>This group with another place among its siblings. Packed children that are in paint order stay packed.</summary>
    internal HtmlRenderVisual WithPaintOrder(int paintOrder) {
        PendingVisuals? pending = Volatile.Read(ref _pending);
        // Reading a pending step numbers the children by position.
        bool staysPacked = pending is { Source: HtmlRenderPackedVisuals } && (pending.Offsets.Length > 0 || IsInPaintOrder(Visuals));
        return CopyStackingContextTo(staysPacked
            ? new HtmlRenderSemanticGroup(this, X, Y, LayoutY, paintOrder, pending, visuals: null)
            : ProjectPaint(Visuals, 0D, 0D, paintOrder));
    }

    private static bool IsInPaintOrder(IReadOnlyList<HtmlRenderVisual> visuals) {
        for (int index = 1; index < visuals.Count; index++) if (visuals[index - 1].PaintOrder > visuals[index].PaintOrder) return false;
        return true;
    }

    private static ReadOnlyCollection<HtmlRenderVisual> OrderVisuals(IEnumerable<HtmlRenderVisual> visuals) {
        ArgumentNullException.ThrowIfNull(visuals);
        HtmlRenderVisual[] materialized = visuals.ToArray();
        return new(IsInPaintOrder(materialized) ? materialized : materialized.OrderBy(item => item.PaintOrder).ToArray());
    }
}
