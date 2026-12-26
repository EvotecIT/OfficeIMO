namespace OfficeIMO.Pdf;

internal static partial class PdfStructTreeRootDictionaryBuilder {
    internal static string BuildEmptyStructTreeRootDictionary() {
        return "<< /Type /StructTreeRoot /K [] /RoleMap << >> >>\n";
    }

    internal static string BuildStructTreeRootDictionary(IReadOnlyList<int> childElementIds, int parentTreeId, int parentTreeNextKey, IEnumerable<string>? structureTypes = null, int? idTreeId = null, int? namespaceId = null, bool pdf14Types = false) {
        Guard.NotNull(childElementIds, nameof(childElementIds));
        if (parentTreeNextKey < 0) {
            throw new ArgumentOutOfRangeException(nameof(parentTreeNextKey), parentTreeNextKey, "PDF parent-tree next key must be non-negative.");
        }

        var sb = new StringBuilder();
        sb.Append("<< /Type /StructTreeRoot /K ");
        AppendReferenceArray(sb, childElementIds);
        if (parentTreeId > 0) {
            sb.Append(" /ParentTree ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, parentTreeId);
            sb.Append(" /ParentTreeNextKey ")
                .Append(parentTreeNextKey.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        if (idTreeId.HasValue) {
            sb.Append(" /IDTree ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, idTreeId.Value);
        }
        if (namespaceId.HasValue) {
            sb.Append(" /Namespaces [");
            PdfSyntaxEscaper.AppendIndirectReference(sb, namespaceId.Value);
            sb.Append(']');
        }
        sb.Append(" /RoleMap <<");
        foreach (string type in (structureTypes ?? Enumerable.Empty<string>()).Distinct(StringComparer.Ordinal).OrderBy(type => type, StringComparer.Ordinal)) {
            if (StandardRole(type, pdf14Types) is string role) sb.Append(" /").Append(type).Append(" /").Append(role);
        }
        sb.Append(" >> >>\n");
        return sb.ToString();
    }

    /// <summary>The standard type that a structure type maps to, or null when the type is itself a standard one.</summary>
    private static string? StandardRole(string type, bool pdf14Types) => type switch {
        "H7" or "H8" or "H9" => "H6",
        // PDF 1.5 added these types, so files of an earlier version map them to those PDF 1.4 defines.
        "THead" or "TBody" or "TFoot" when pdf14Types => "NonStruct",
        "Annot" or "Ruby" or "RB" or "RT" or "RP" or "Warichu" or "WT" or "WP" when pdf14Types => "Span",
        _ => null
    };

    internal static string BuildDocumentStructElement(int structTreeRootId, IReadOnlyList<int> childElementIds, string? language = null) {
        Guard.NotNull(childElementIds, nameof(childElementIds));
        var sb = new StringBuilder();
        sb.Append("<< /Type /StructElem /S /Document /P ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, structTreeRootId);
        sb.Append(" /K ");
        AppendReferenceArray(sb, childElementIds);
        if (!string.IsNullOrWhiteSpace(language)) {
            sb.Append(" /Lang ")
                .Append(PdfSyntaxEscaper.TextString(language!));
        }

        sb.Append(" >>\n");
        return sb.ToString();
    }

    internal static string BuildFigureStructElement(int parentId, int pageId, int markedContentId, string alternativeText, int? contentStreamObjectId = null) {
        var sb = new StringBuilder();
        AppendFigureStructElementBody(sb, parentId, pageId, markedContentId, alternativeText, contentStreamObjectId);
        return sb.Append(" >>\n").ToString();
    }

    /// <summary>Writes a figure element dictionary without its closing delimiter, so metadata can follow it.</summary>
    internal static void AppendFigureStructElementBody(StringBuilder sb, int parentId, int pageId, int markedContentId, string alternativeText, int? contentStreamObjectId = null) {
        Guard.NotNullOrWhiteSpace(alternativeText, nameof(alternativeText));
        AppendStructElementBody(sb, parentId, pageId, "Figure", markedContentId, alternativeText, contentStreamObjectId: contentStreamObjectId);
    }

    internal static string BuildTextStructElement(int parentId, int pageId, string structureType, int markedContentId, string tableHeaderScope = "", int tableColumnSpan = 1, int tableRowSpan = 1, IReadOnlyList<int>? additionalMarkedContentIds = null, int? contentStreamObjectId = null, IReadOnlyList<int?>? additionalContentStreamObjectIds = null, IReadOnlyList<string>? tableHeaders = null) {
        var sb = new StringBuilder();
        AppendTextStructElementBody(sb, parentId, pageId, structureType, markedContentId, tableHeaderScope, tableColumnSpan, tableRowSpan, additionalMarkedContentIds, contentStreamObjectId, additionalContentStreamObjectIds, tableHeaders);
        return sb.Append(" >>\n").ToString();
    }

    /// <summary>Writes a text element dictionary without its closing delimiter, so metadata can follow it.</summary>
    internal static void AppendTextStructElementBody(StringBuilder sb, int parentId, int pageId, string structureType, int markedContentId, string tableHeaderScope = "", int tableColumnSpan = 1, int tableRowSpan = 1, IReadOnlyList<int>? additionalMarkedContentIds = null, int? contentStreamObjectId = null, IReadOnlyList<int?>? additionalContentStreamObjectIds = null, IReadOnlyList<string>? tableHeaders = null, string? alternativeText = null, Func<string, int?>? shareTableAttributes = null) {
        Guard.NotNullOrWhiteSpace(structureType, nameof(structureType));
        AppendStructElementBody(sb, parentId, pageId, structureType, markedContentId, alternativeText, tableHeaderScope, tableColumnSpan, tableRowSpan, additionalMarkedContentIds, contentStreamObjectId, additionalContentStreamObjectIds, tableHeaders, shareTableAttributes);
    }

    internal static string BuildContainerStructElement(int parentId, int pageId, string structureType, IReadOnlyList<int> childElementIds, string tableHeaderScope = "", int tableColumnSpan = 1, int tableRowSpan = 1, string? alternativeText = null, bool includePageReference = true, IReadOnlyList<int>? associatedFileIds = null, string? elementId = null, IReadOnlyList<string>? tableHeaders = null) {
        var sb = new StringBuilder();
        AppendContainerStructElementBody(sb, parentId, pageId, structureType, childElementIds, tableHeaderScope, tableColumnSpan, tableRowSpan, alternativeText, includePageReference, associatedFileIds, elementId, tableHeaders);
        return sb.Append(" >>\n").ToString();
    }

    /// <summary>Writes a container element dictionary without its closing delimiter, so metadata can follow it.</summary>
    internal static void AppendContainerStructElementBody(StringBuilder sb, int parentId, int pageId, string structureType, IReadOnlyList<int> childElementIds, string tableHeaderScope = "", int tableColumnSpan = 1, int tableRowSpan = 1, string? alternativeText = null, bool includePageReference = true, IReadOnlyList<int>? associatedFileIds = null, string? elementId = null, IReadOnlyList<string>? tableHeaders = null, Func<string, int?>? shareTableAttributes = null) {
        Guard.NotNullOrWhiteSpace(structureType, nameof(structureType));
        Guard.NotNull(childElementIds, nameof(childElementIds));
        sb.Append("<< /Type /StructElem /S /")
            .Append(structureType)
            .Append(" /P ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, parentId);
        if (includePageReference) {
            sb.Append(" /Pg ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, pageId);
        }

        sb.Append(" /K ");
        AppendReferenceArray(sb, childElementIds);
        if (ShouldEmitTableAttributes(structureType, tableHeaderScope, tableColumnSpan, tableRowSpan, tableHeaders)) {
            AppendTableAttributes(sb, structureType, tableHeaderScope, tableColumnSpan, tableRowSpan, tableHeaders, shareTableAttributes);
        }

        if (!string.IsNullOrWhiteSpace(alternativeText)) {
            sb.Append(" /Alt ")
                .Append(PdfSyntaxEscaper.TextString(alternativeText!));
        }

        if (elementId != null) sb.Append(" /ID ").Append(PdfSyntaxEscaper.TextString(elementId));

        if (associatedFileIds != null && associatedFileIds.Count > 0) {
            sb.Append(" /AF ");
            AppendReferenceArray(sb, associatedFileIds);
        }
    }

    internal static string BuildAnnotationStructElement(int parentId, int pageId, int annotationObjectId, int? markedContentId = null, IReadOnlyList<int>? additionalMarkedContentIds = null, IReadOnlyList<int>? additionalAnnotationObjectIds = null, string structureType = "Link", string? alternativeText = null, int? contentStreamObjectId = null, IReadOnlyList<int?>? additionalContentStreamObjectIds = null, IReadOnlyList<int>? childElementIds = null) {
        var sb = new StringBuilder();
        AppendAnnotationStructElementBody(sb, parentId, pageId, annotationObjectId, markedContentId, additionalMarkedContentIds, additionalAnnotationObjectIds, structureType, alternativeText, contentStreamObjectId, additionalContentStreamObjectIds, childElementIds);
        return sb.Append(" >>\n").ToString();
    }

    /// <summary>Writes an annotation element dictionary without its closing delimiter, so metadata can follow it.</summary>
    internal static void AppendAnnotationStructElementBody(StringBuilder sb, int parentId, int pageId, int annotationObjectId, int? markedContentId = null, IReadOnlyList<int>? additionalMarkedContentIds = null, IReadOnlyList<int>? additionalAnnotationObjectIds = null, string structureType = "Link", string? alternativeText = null, int? contentStreamObjectId = null, IReadOnlyList<int?>? additionalContentStreamObjectIds = null, IReadOnlyList<int>? childElementIds = null) {
        if (annotationObjectId <= 0) {
            throw new ArgumentOutOfRangeException(nameof(annotationObjectId), annotationObjectId, "PDF annotation object id must be positive.");
        }

        Guard.NotNullOrWhiteSpace(structureType, nameof(structureType));
        bool hasAdditionalAnnotationObjects = additionalAnnotationObjectIds != null && additionalAnnotationObjectIds.Count > 0;
        sb.Append("<< /Type /StructElem /S /")
            .Append(PdfSyntaxEscaper.Name(structureType))
            .Append(" /P ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, parentId);
        sb.Append(" /Pg ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, pageId);
        sb.Append(" /K ");
        if (markedContentId.HasValue) {
            sb.Append('[');
            AppendMarkedContentReference(sb, pageId, markedContentId.Value, contentStreamObjectId);
            if (additionalMarkedContentIds != null) {
                for (int i = 0; i < additionalMarkedContentIds.Count; i++) {
                    sb.Append(' ');
                    AppendMarkedContentReference(sb, pageId, additionalMarkedContentIds[i], ContentStreamAt(additionalContentStreamObjectIds, i));
                }
            }

            sb.Append(" << /Type /OBJR /Obj ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, annotationObjectId);
            sb.Append(" >>");
            AppendAdditionalObjectReferences(sb, additionalAnnotationObjectIds);
            sb.Append(']');
        } else if (childElementIds != null && childElementIds.Count > 0) {
            sb.Append('[');
            foreach (int child in childElementIds) {
                PdfSyntaxEscaper.AppendIndirectReference(sb, child);
                sb.Append(' ');
            }
            sb.Append("<< /Type /OBJR /Obj ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, annotationObjectId);
            sb.Append(" >>");
            AppendAdditionalObjectReferences(sb, additionalAnnotationObjectIds);
            sb.Append(']');
        } else if (hasAdditionalAnnotationObjects) {
            sb.Append('[').Append("<< /Type /OBJR /Obj ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, annotationObjectId);
            sb.Append(" >>");
            AppendAdditionalObjectReferences(sb, additionalAnnotationObjectIds);
            sb.Append(']');
        } else {
            sb.Append("<< /Type /OBJR /Obj ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, annotationObjectId);
            sb.Append(" >>");
        }

        if (!string.IsNullOrWhiteSpace(alternativeText)) {
            sb.Append(" /Alt ")
                .Append(PdfSyntaxEscaper.TextString(alternativeText!));
        }
    }

    private static void AppendAdditionalObjectReferences(StringBuilder sb, IReadOnlyList<int>? additionalAnnotationObjectIds) {
        if (additionalAnnotationObjectIds == null) {
            return;
        }

        for (int i = 0; i < additionalAnnotationObjectIds.Count; i++) {
            int objectId = additionalAnnotationObjectIds[i];
            if (objectId <= 0) {
                throw new ArgumentOutOfRangeException(nameof(additionalAnnotationObjectIds), objectId, "PDF annotation object id must be positive.");
            }

            sb.Append(" << /Type /OBJR /Obj ");
            PdfSyntaxEscaper.AppendIndirectReference(sb, objectId);
            sb.Append(" >>");
        }
    }

    private static void AppendMarkedContentReference(StringBuilder sb, int pageId, int markedContentId, int? contentStreamObjectId = null) {
        if (markedContentId < 0) {
            throw new ArgumentOutOfRangeException(nameof(markedContentId), markedContentId, "PDF marked-content id must be non-negative.");
        }

        string id = markedContentId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (!contentStreamObjectId.HasValue) {
            // The element's own /Pg already names the page, so its page content is referenced by the bare identifier.
            sb.Append(id);
            return;
        }

        sb.Append("<< /Type /MCR /Pg ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, pageId);
        sb.Append(" /Stm ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, contentStreamObjectId.Value);
        sb.Append(" /MCID ")
            .Append(id)
            .Append(" >>");
    }

    private static void AppendStructElementBody(StringBuilder sb, int parentId, int pageId, string structureType, int markedContentId, string? alternativeText, string tableHeaderScope = "", int tableColumnSpan = 1, int tableRowSpan = 1, IReadOnlyList<int>? additionalMarkedContentIds = null, int? contentStreamObjectId = null, IReadOnlyList<int?>? additionalContentStreamObjectIds = null, IReadOnlyList<string>? tableHeaders = null, Func<string, int?>? shareTableAttributes = null) {
        sb.Append("<< /Type /StructElem /S /")
            .Append(structureType)
            .Append(" /P ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, parentId);
        sb.Append(" /Pg ");
        PdfSyntaxEscaper.AppendIndirectReference(sb, pageId);
        sb.Append(" /K ");
        if (additionalMarkedContentIds != null && additionalMarkedContentIds.Count > 0) {
            sb.Append('[');
            AppendMarkedContentReference(sb, pageId, markedContentId, contentStreamObjectId);
            for (int i = 0; i < additionalMarkedContentIds.Count; i++) {
                sb.Append(' ');
                AppendMarkedContentReference(sb, pageId, additionalMarkedContentIds[i], ContentStreamAt(additionalContentStreamObjectIds, i));
            }

            sb.Append(']');
        } else {
            AppendMarkedContentReference(sb, pageId, markedContentId, contentStreamObjectId);
        }

        if (!string.IsNullOrWhiteSpace(alternativeText)) {
            sb.Append(" /Alt ")
                .Append(PdfSyntaxEscaper.TextString(alternativeText!));
        }

        if (ShouldEmitTableAttributes(structureType, tableHeaderScope, tableColumnSpan, tableRowSpan, tableHeaders)) {
            AppendTableAttributes(sb, structureType, tableHeaderScope, tableColumnSpan, tableRowSpan, tableHeaders, shareTableAttributes);
        }
    }

    private static int? ContentStreamAt(IReadOnlyList<int?>? contentStreamObjectIds, int index) {
        return contentStreamObjectIds != null && index >= 0 && index < contentStreamObjectIds.Count
            ? contentStreamObjectIds[index]
            : null;
    }

    private static bool ShouldEmitTableAttributes(string structureType, string tableHeaderScope, int tableColumnSpan, int tableRowSpan, IReadOnlyList<string>? tableHeaders) {
        bool tableCell = string.Equals(structureType, "TH", StringComparison.Ordinal) || string.Equals(structureType, "TD", StringComparison.Ordinal);
        if (!tableCell) {
            return false;
        }

        return (string.Equals(structureType, "TH", StringComparison.Ordinal) && !string.IsNullOrWhiteSpace(tableHeaderScope)) ||
            tableColumnSpan > 1 ||
            tableRowSpan > 1 || tableHeaders?.Count > 0;
    }

    private static void AppendTableAttributes(StringBuilder sb, string structureType, string tableHeaderScope, int tableColumnSpan, int tableRowSpan, IReadOnlyList<string>? tableHeaders, Func<string, int?>? shareTableAttributes) {
        sb.Append(" /A ");
        int start = sb.Length;
        sb.Append("<< /O /Table");
        if (tableHeaders != null && tableHeaders.Count > 0) {
            sb.Append(" /Headers [");
            foreach (string header in tableHeaders) sb.Append(PdfSyntaxEscaper.TextString(header)).Append(' ');
            sb.Append(']');
        }
        if (string.Equals(structureType, "TH", StringComparison.Ordinal) && !string.IsNullOrWhiteSpace(tableHeaderScope)) {
            sb.Append(" /Scope /")
                .Append(PdfSyntaxEscaper.Name(tableHeaderScope));
        }

        if (tableColumnSpan > 1) {
            sb.Append(" /ColSpan ")
                .Append(tableColumnSpan.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        if (tableRowSpan > 1) {
            sb.Append(" /RowSpan ")
                .Append(tableRowSpan.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        sb.Append(" >>");
        if (shareTableAttributes?.Invoke(sb.ToString(start, sb.Length - start)) is { } sharedId) {
            sb.Length = start;
            PdfSyntaxEscaper.AppendIndirectReference(sb, sharedId);
        }
    }

    internal static string BuildParentTree(IReadOnlyList<ParentTreeEntry> entries) {
        Guard.NotNull(entries, nameof(entries));
        ParentTreeEntry[] orderedEntries = entries.OrderBy(entry => entry.StructParentIndex).ToArray();
        for (int i = 1; i < orderedEntries.Length; i++) {
            if (orderedEntries[i - 1].StructParentIndex == orderedEntries[i].StructParentIndex) {
                throw new ArgumentException("PDF parent-tree indexes must be unique.", nameof(entries));
            }
        }

        var sb = new StringBuilder();
        sb.Append("<< /Nums [");
        for (int i = 0; i < orderedEntries.Length; i++) {
            if (i > 0) {
                sb.Append(' ');
            }

            sb.Append(orderedEntries[i].StructParentIndex.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .Append(' ');
            if (orderedEntries[i].IsArrayEntry) {
                AppendNullableReferenceArray(sb, orderedEntries[i].StructElementIds);
            } else {
                PdfSyntaxEscaper.AppendIndirectReference(sb, orderedEntries[i].StructElementId);
            }
        }

        sb.Append("] >>\n");
        return sb.ToString();
    }

    private static void AppendReferenceArray(StringBuilder sb, IReadOnlyList<int> objectIds) {
        sb.Append('[');
        for (int i = 0; i < objectIds.Count; i++) {
            if (i > 0) {
                sb.Append(' ');
            }

            PdfSyntaxEscaper.AppendIndirectReference(sb, objectIds[i]);
        }

        sb.Append(']');
    }

    private static void AppendNullableReferenceArray(StringBuilder sb, IReadOnlyList<int?> objectIds) {
        sb.Append('[');
        for (int i = 0; i < objectIds.Count; i++) {
            if (i > 0) sb.Append(' ');
            if (objectIds[i].HasValue) PdfSyntaxEscaper.AppendIndirectReference(sb, objectIds[i]!.Value);
            else sb.Append("null");
        }

        sb.Append(']');
    }

    internal sealed class ParentTreeEntry {
        private ParentTreeEntry(int structParentIndex, IReadOnlyList<int?>? structElementIds, int structElementId) {
            if (structParentIndex < 0) {
                throw new ArgumentOutOfRangeException(nameof(structParentIndex), structParentIndex, "PDF parent-tree index must be non-negative.");
            }

            StructParentIndex = structParentIndex;
            IsArrayEntry = structElementIds != null;
            StructElementIds = structElementIds ?? Array.Empty<int?>();
            StructElementId = structElementId;
        }

        public int StructParentIndex { get; }

        public IReadOnlyList<int?> StructElementIds { get; }

        public int StructElementId { get; }

        public bool IsArrayEntry { get; }

        public static ParentTreeEntry ForMarkedContentPage(int structParentIndex, IReadOnlyList<int> structElementIds) {
            Guard.NotNull(structElementIds, nameof(structElementIds));
            return new ParentTreeEntry(structParentIndex, structElementIds.Select(id => (int?)id).ToArray(), 0);
        }

        public static ParentTreeEntry ForMarkedContentPage(int structParentIndex, IReadOnlyList<int?> structElementIds) {
            Guard.NotNull(structElementIds, nameof(structElementIds));
            return new ParentTreeEntry(structParentIndex, structElementIds, 0);
        }

        public static ParentTreeEntry ForMarkedContentContainer(int structParentIndex, IReadOnlyList<int?> structElementIds) {
            Guard.NotNull(structElementIds, nameof(structElementIds));
            return new ParentTreeEntry(structParentIndex, structElementIds, 0);
        }

        public static ParentTreeEntry ForObjectReference(int structParentIndex, int structElementId) {
            if (structElementId <= 0) {
                throw new ArgumentOutOfRangeException(nameof(structElementId), structElementId, "PDF structure element id must be positive.");
            }

            return new ParentTreeEntry(structParentIndex, null, structElementId);
        }
    }
}
