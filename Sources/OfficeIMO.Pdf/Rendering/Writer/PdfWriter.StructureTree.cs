using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static void BuildGeneratedStructTree(IList<byte[]> objects, IReadOnlyList<LayoutResult.Page> pages, List<int> pageIds, int structTreeRootId, string? documentLanguage, bool pdf20 = false, bool pdf14Types = false) {
        if (!pdf20 && !pages.Any(page => page.StructElements.Count > 0)) {
            ReplaceObject(objects, structTreeRootId, PdfStructTreeRootDictionaryBuilder.BuildEmptyStructTreeRootDictionary());
            return;
        }

        int documentStructElementId = ReserveObject(objects);
        var documentChildren = new List<PageStructElement>();
        var parentTreeEntries = new List<PdfStructTreeRootDictionaryBuilder.ParentTreeEntry>();
        LinkStructureTree(pages);
        MergeStructureLeaves(pages);
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            LayoutResult.Page page = pages[pageIndex];
            for (int elementIndex = 0; elementIndex < page.StructElements.Count; elementIndex++) {
                PageStructElement element = page.StructElements[elementIndex];
                if (element.MergedInto == null) element.ObjectId = ReserveObject(objects);
            }
        }
        AliasMergedStructureObjectIds(pages);

        int? namespaceId = pdf20 ? AddObject(objects, "<< /Type /Namespace /NS (http://iso.org/pdf2/ssn) >>\n") : null;
        AssociateTableHeaders(pages);
        var structureChildren = new StructureChildIndex(pages);
        var elementText = new StringBuilder(256);
        // Cells of one column name the same headers. Attributes used again and again get an object of their own.
        var tableAttributes = new Dictionary<string, (int Uses, int? ObjectId)>(StringComparer.Ordinal);
        int? ShareTableAttributes(string attributes) {
            tableAttributes.TryGetValue(attributes, out (int Uses, int? ObjectId) shared);
            shared.Uses++;
            if (shared.Uses == 3) shared.ObjectId = AddObject(objects, attributes + "\n");
            tableAttributes[attributes] = shared;
            return shared.ObjectId;
        }
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            LayoutResult.Page page = pages[pageIndex];
            if (page.StructElements.Count == 0) {
                continue;
            }

            for (int elementIndex = 0; elementIndex < page.StructElements.Count; elementIndex++) {
                PageStructElement element = page.StructElements[elementIndex];
                if (element.MergedInto != null) continue;
                // An element that absorbed its only leaf owns that leaf's marked content.
                PageStructElement content = element.MergedContent ?? element;
                int? markedContentId = content.MarkedContentId;
                List<int>? additionalMarkedContentIds = content.AdditionalMarkedContentIds;
                int? contentStreamObjectId = markedContentId.HasValue
                    ? FindMarkedContentStreamObjectId(page, markedContentId.Value)
                    : null;
                List<int?>? additionalContentStreamObjectIds = additionalMarkedContentIds?
                    .Select(id => FindMarkedContentStreamObjectId(page, id))
                    .ToList();
                int parentObjectId = element.ParentElement != null
                    ? element.ParentElement.ObjectId
                    : element.ParentElementIndex.HasValue &&
                    element.ParentElementIndex.Value >= 0 &&
                    element.ParentElementIndex.Value < page.StructElements.Count
                        ? page.StructElements[element.ParentElementIndex.Value].ObjectId
                        : documentStructElementId;
                string[]? headers = element.TableHeaderIds;
                // Each element is written into one reused builder and encoded once into its object bytes.
                elementText.Clear();
                if (element.AnnotationObjectId.HasValue) {
                    PdfStructTreeRootDictionaryBuilder.AppendAnnotationStructElementBody(
                        elementText,
                        parentObjectId,
                        pageIds[pageIndex],
                        element.AnnotationObjectId.Value,
                        element.MarkedContentId,
                        element.AdditionalMarkedContentIds,
                        element.AdditionalAnnotationObjectIds,
                        element.StructureType,
                        element.AlternativeText,
                        contentStreamObjectId,
                        additionalContentStreamObjectIds,
                        childElementIds: structureChildren.GetChildren(page, element, elementIndex));
                } else if (markedContentId.HasValue) {
                    if (string.Equals(element.StructureType, "Figure", StringComparison.Ordinal)) {
                        PdfStructTreeRootDictionaryBuilder.AppendFigureStructElementBody(
                            elementText,
                            parentObjectId,
                            pageIds[pageIndex],
                            markedContentId.Value,
                            element.AlternativeText,
                            contentStreamObjectId);
                    } else {
                        PdfStructTreeRootDictionaryBuilder.AppendTextStructElementBody(
                            elementText,
                            parentObjectId,
                            pageIds[pageIndex],
                            element.StructureType,
                            markedContentId.Value,
                            element.TableHeaderScope,
                            element.TableColumnSpan,
                            element.TableRowSpan,
                            additionalMarkedContentIds,
                            contentStreamObjectId,
                            additionalContentStreamObjectIds, tableHeaders: headers,
                            alternativeText: element.StructureType == "Formula" && element.AlternativeText.Length > 0 ? element.AlternativeText : null,
                            shareTableAttributes: ShareTableAttributes);
                    }
                } else {
                    PdfStructTreeRootDictionaryBuilder.AppendContainerStructElementBody(
                        elementText,
                        parentObjectId,
                        pageIds[pageIndex],
                        element.StructureType,
                        structureChildren.GetChildren(page, element, elementIndex),
                        element.TableHeaderScope,
                        element.TableColumnSpan,
                        element.TableRowSpan,
                        element.AlternativeText,
                        includePageReference: !element.SpansPages,
                        associatedFileIds: element.AssociatedFileIds,
                        tableHeaders: headers,
                        shareTableAttributes: ShareTableAttributes);
                }

                string? language = element.Language;
                if (string.Equals(language, InheritedStructureLanguage(element, documentLanguage), StringComparison.OrdinalIgnoreCase)) language = null;
                string? listAttributes = null;
                if (element.StructureType == "L" && element.ListNumbering.HasValue) {
                    PdfListNumbering numbering = element.ListNumbering.Value;
                    if (!pdf20 && numbering >= PdfListNumbering.Ordered)
                        throw new NotSupportedException("The selected list numbering attribute requires PDF 2.0.");
                    listAttributes = " /A << /O /List /ListNumbering /" + (numbering == PdfListNumbering.DecimalNumbers ? "Decimal" : numbering.ToString()) + " >> ";
                }
                if (element.ActualText != null) elementText.Append(" /ActualText ").Append(PdfSyntaxEscaper.TextString(element.ActualText));
                PdfStructTreeRootDictionaryBuilder.CloseStructElement(elementText, namespaceId, language, StructureId(element), listAttributes);
                ReplaceObject(objects, element.ObjectId, elementText);
            }

            var pageMarkedContentElements = new List<(int MarkedContentId, int ObjectId)>();
            foreach (PageStructElement element in page.StructElements.Where(element => element.MarkedContentId.HasValue)) {
                pageMarkedContentElements.Add((element.MarkedContentId!.Value, element.ObjectId));
                if (element.AdditionalMarkedContentIds != null) {
                    for (int additionalIndex = 0; additionalIndex < element.AdditionalMarkedContentIds.Count; additionalIndex++) {
                        pageMarkedContentElements.Add((element.AdditionalMarkedContentIds[additionalIndex], element.ObjectId));
                    }
                }
            }

            var pageOwnedMappings = pageMarkedContentElements
                .Where(mapping => FindMarkedContentStreamObjectId(page, mapping.MarkedContentId) == null)
                .ToList();
            var pageElementIds = BuildMarkedContentParentArray(pageOwnedMappings);

            for (int elementIndex = 0; elementIndex < page.StructElements.Count; elementIndex++) {
                PageStructElement element = page.StructElements[elementIndex];
                if (!element.ParentElementIndex.HasValue && element.ParentElement == null) {
                    documentChildren.Add(element);
                }
            }

            if (page.StructParentIndex.HasValue && pageElementIds.Count > 0) {
                parentTreeEntries.Add(PdfStructTreeRootDictionaryBuilder.ParentTreeEntry.ForMarkedContentPage(page.StructParentIndex.Value, pageElementIds));
            }

            foreach (PageEffectGroup effect in page.EffectGroups.Where(effect => effect.StructParentIndex.HasValue && effect.MarkedContentIds.Count > 0)) {
                var effectMappings = pageMarkedContentElements
                    .Where(mapping => effect.MarkedContentIds.Contains(mapping.MarkedContentId))
                    .ToList();
                var effectElementIds = BuildMarkedContentParentArray(effectMappings);
                if (effectElementIds.Count > 0) {
                    parentTreeEntries.Add(PdfStructTreeRootDictionaryBuilder.ParentTreeEntry.ForMarkedContentContainer(effect.StructParentIndex!.Value, effectElementIds));
                }
            }

            foreach (PageStructElement element in page.StructElements.Where(element => element.AnnotationObjectId.HasValue && element.AnnotationStructParentIndex.HasValue).OrderBy(element => element.AnnotationStructParentIndex!.Value)) {
                parentTreeEntries.Add(PdfStructTreeRootDictionaryBuilder.ParentTreeEntry.ForObjectReference(element.AnnotationStructParentIndex!.Value, element.ObjectId));
                if (element.AdditionalAnnotationStructParentIndexes != null) {
                    for (int additionalIndex = 0; additionalIndex < element.AdditionalAnnotationStructParentIndexes.Count; additionalIndex++) {
                        parentTreeEntries.Add(PdfStructTreeRootDictionaryBuilder.ParentTreeEntry.ForObjectReference(element.AdditionalAnnotationStructParentIndexes[additionalIndex], element.ObjectId));
                    }
                }
            }
        }

        List<int> documentChildElementIds = OrderStructureChildren(documentChildren);
        string documentElement = PdfStructTreeRootDictionaryBuilder.BuildDocumentStructElement(structTreeRootId, documentChildElementIds, documentLanguage);
        ReplaceObject(objects, documentStructElementId, PdfStructTreeRootDictionaryBuilder.WithStructureMetadata(documentElement, namespaceId));
        int parentTreeId = AddObject(objects, PdfStructTreeRootDictionaryBuilder.BuildParentTree(parentTreeEntries, value => AddObject(objects, value)));
        int parentTreeNextKey = parentTreeEntries.Count == 0
            ? 0
            : parentTreeEntries.Max(entry => entry.StructParentIndex) + 1;
        ReplaceObject(objects, structTreeRootId, PdfStructTreeRootDictionaryBuilder.BuildStructTreeRootDictionary(new[] { documentStructElementId }, parentTreeId, parentTreeNextKey,
            pages.SelectMany(page => page.StructElements).Select(element => element.StructureType), BuildStructureIdTree(objects, pages), namespaceId, pdf14Types));
    }

    // A paragraph/cell/heading with interleaved links owns ordered Span/Link children.
    // Keeping all text MCIDs on its original leaf would move trailing text before links.
    private static void PromoteTextStructureContainer(LayoutResult.Page page, int? index) {
        if (!index.HasValue) return;
        PageStructElement element = page.StructElements[index.Value];
        if (!element.MarkedContentId.HasValue) return;
        page.StructElements.Add(new PageStructElement {
            MarkedContentId = element.MarkedContentId,
            AdditionalMarkedContentIds = element.AdditionalMarkedContentIds,
            StructureType = "Span",
            ParentElementIndex = index
        });
        element.MarkedContentId = null;
        element.AdditionalMarkedContentIds = null;
    }

    // Object numbers provide document-local uniqueness, including notes repeated across pages.
    private static string NoteStructureId(int objectId) => "note-" + objectId.ToString(System.Globalization.CultureInfo.InvariantCulture);

    private static int? BuildStructureIdTree(IList<byte[]> objects, IReadOnlyList<LayoutResult.Page> pages) {
        var notes = pages.SelectMany(page => page.StructElements)
            .Where(element => StructureId(element) != null)
            .OrderBy(element => StructureId(element), StringComparer.Ordinal).ToArray();
        if (notes.Length == 0) return null;
        var names = new StringBuilder("<< /Names [");
        foreach (var note in notes) {
            names.Append(PdfSyntaxEscaper.TextString(StructureId(note)!)).Append(' ')
                .Append(PdfSyntaxEscaper.IndirectReference(note.ObjectId)).Append(' ');
        }
        return AddObject(objects, names.Append("] >>\n").ToString());
    }
}
