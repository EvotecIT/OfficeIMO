namespace OfficeIMO.Pdf;

/// <summary>
/// Decides how a full rewrite writes objects and the cross-reference: the way its source does. A source whose rules
/// allow only classic files (PDF/A-1, and PDF/X by caution) is written as a classic file whatever it holds.
/// </summary>
internal static class PdfRewriteFileForm {
    /// <summary>Returns the form for a rewrite of <paramref name="source"/>. Read it before the object graph is edited.</summary>
    internal static PdfFileForm Resolve(PdfReadDocument source, PdfFileVersion outputVersion) =>
        Limit(Read(source), outputVersion);

    /// <summary>Object and cross-reference streams need PDF 1.5. The version is never raised only to keep them.</summary>
    internal static PdfFileForm Limit(PdfFileForm sourceForm, PdfFileVersion outputVersion) =>
        outputVersion < PdfFileVersion.Pdf15 ? PdfFileForm.ClassicTable : sourceForm;

    /// <summary>Returns the form that the source has and that its standard allows.</summary>
    internal static PdfFileForm Read(PdfReadDocument source) {
        if (!source.Security.HasXrefStreams && !source.Security.HasObjectStreams) return PdfFileForm.ClassicTable;
        PdfFileForm form = Read(source.Objects);
        return form == PdfFileForm.ClassicTable || RequiresClassicFile(source) ? PdfFileForm.ClassicTable : form;
    }

    /// <summary>Returns the form that parsed objects show, from their types rather than from names in the raw bytes.</summary>
    internal static PdfFileForm Read(Dictionary<int, PdfIndirectObject> objects) {
        PdfFileForm form = PdfFileForm.ClassicTable;
        foreach (PdfIndirectObject indirect in objects.Values) {
            // Only dictionaries are left unbuilt by the parser.
            if (indirect.TryGetUnbuiltSummary(out _) || indirect.Value is not PdfStream stream) continue;
            switch (stream.Dictionary.Get<PdfName>("Type")?.Name) {
                case "ObjStm": return PdfFileForm.ObjectStreams;
                case "XRef": form = PdfFileForm.CrossReferenceStream; break;
            }
        }
        return form;
    }

    /// <summary>Drops the streams that only hold the source file together, so a rewrite does not copy them as content.</summary>
    internal static void RemoveFileStructure(Dictionary<int, PdfIndirectObject> objects) {
        int[] numbers = objects.Where(static pair => !pair.Value.TryGetUnbuiltSummary(out _) && pair.Value.Value is PdfStream stream &&
            stream.Dictionary.Get<PdfName>("Type")?.Name is "ObjStm" or "XRef").Select(static pair => pair.Key).ToArray();
        foreach (int number in numbers) objects.Remove(number);
    }

    private static bool RequiresClassicFile(PdfReadDocument source) {
        PdfXmpMetadataInfo? xmp = source.UncheckedXmpMetadata;
        return xmp?.PdfAPart == 1 || xmp?.HasPdfXIdentification == true ||
            !string.IsNullOrEmpty(source.UncheckedMetadata.PdfXVersion);
    }
}
