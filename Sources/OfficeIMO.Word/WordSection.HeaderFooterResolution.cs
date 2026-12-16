namespace OfficeIMO.Word;

public partial class WordSection {
    internal WordHeader? ResolveDefaultHeader() => ResolveHeader(OfficeHeaderFooterKind.Default);
    internal WordHeader? ResolveFirstHeader() => ResolveHeader(OfficeHeaderFooterKind.First);
    internal WordHeader? ResolveEvenHeader() => ResolveHeader(OfficeHeaderFooterKind.Even);
    internal WordFooter? ResolveDefaultFooter() => ResolveFooter(OfficeHeaderFooterKind.Default);
    internal WordFooter? ResolveFirstFooter() => ResolveFooter(OfficeHeaderFooterKind.First);
    internal WordFooter? ResolveEvenFooter() => ResolveFooter(OfficeHeaderFooterKind.Even);

    // Omitted section-local references inherit the preceding story of that
    // role. An explicit reference, including an empty part, ends the search.
    // Keep the authored slots unchanged so callers can still inspect linkage.
    private WordHeader? ResolveHeader(OfficeHeaderFooterKind kind) {
        var snapshot = WordHeaderFooterResolutionSnapshot.Current(_document);
        if (snapshot != null && snapshot.TryGet(this, out var stories)) return stories.Header(kind);
        for (int index = GetSectionOrdinal(); index >= 0; index--) {
            WordSection section = _document.Sections[index];
            if (!section.HasRunningStoryReference("headerReference", kind)) continue;
            return section.PageSetup.GetHeader(kind);
        }
        return null;
    }

    private WordFooter? ResolveFooter(OfficeHeaderFooterKind kind) {
        var snapshot = WordHeaderFooterResolutionSnapshot.Current(_document);
        if (snapshot != null && snapshot.TryGet(this, out var stories)) return stories.Footer(kind);
        for (int index = GetSectionOrdinal(); index >= 0; index--) {
            WordSection section = _document.Sections[index];
            if (!section.HasRunningStoryReference("footerReference", kind)) continue;
            return section.PageSetup.GetFooter(kind);
        }
        return null;
    }
}
