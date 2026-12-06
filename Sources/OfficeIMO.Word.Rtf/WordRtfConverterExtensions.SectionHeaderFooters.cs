namespace OfficeIMO.Word.Rtf;

/// <content>Maps explicit section headers and footers while retaining inheritance through absent references.</content>
public static partial class WordRtfConverterExtensions {
    private static void ApplyFirstPageHeaderFooterSelection(WordSection section, bool enabled) {
        // Selection and declaration are separate: absent references inherit earlier stories.
        OfficeXmlNode properties = section.Node();
        properties.RemoveChildren(WordXml.W, "titlePg");
        if (enabled) properties.Append(properties.CreateElement(WordXml.W, "titlePg"));
    }

    private static void CopySectionHeaderFooters(WordSection source, RtfSection destination, RtfDocument document,
        Dictionary<string, int> revisionAuthors) {
        CopyHeaderFooter(source.PageSetup.GetHeader(WordHeaderFooterType.Default), document, destination.AddHeader, RtfHeaderFooterKind.Header, revisionAuthors);
        CopyHeaderFooter(source.PageSetup.GetHeader(WordHeaderFooterType.First), document, destination.AddHeader, RtfHeaderFooterKind.FirstHeader, revisionAuthors);
        CopyHeaderFooter(source.PageSetup.GetHeader(WordHeaderFooterType.Even), document, destination.AddHeader, RtfHeaderFooterKind.LeftHeader, revisionAuthors);
        CopyHeaderFooter(source.PageSetup.GetFooter(WordHeaderFooterType.Default), document, destination.AddFooter, RtfHeaderFooterKind.Footer, revisionAuthors);
        CopyHeaderFooter(source.PageSetup.GetFooter(WordHeaderFooterType.First), document, destination.AddFooter, RtfHeaderFooterKind.FirstFooter, revisionAuthors);
        CopyHeaderFooter(source.PageSetup.GetFooter(WordHeaderFooterType.Even), document, destination.AddFooter, RtfHeaderFooterKind.LeftFooter, revisionAuthors);
    }

    private static void ApplySectionHeaderFooters(RtfDocument source, WordDocument destination, WordSection[] sections, RtfWordNumberingPlan numbering) {
        var owned = new HashSet<RtfHeaderFooter>(source.Sections.SelectMany(section => section.HeaderFooters));
        for (int index = 0; index < sections.Length; index++) {
            IEnumerable<RtfHeaderFooter> declarations = source.Sections[index].HeaderFooters;
            if (index == 0) declarations = source.HeaderFooters.Where(header => !owned.Contains(header)).Concat(declarations);
            foreach (RtfHeaderFooter declaration in declarations) {
                WordHeaderFooter headerFooter = GetSectionHeaderFooter(destination, sections[index], declaration.Kind);
                foreach (WordParagraph existing in headerFooter.Paragraphs.ToArray()) existing.Remove();
                foreach (RtfParagraph paragraph in declaration.Paragraphs) AppendParagraph(headerFooter, paragraph, source, numbering);
            }
        }
    }

    private static WordHeaderFooter GetSectionHeaderFooter(WordDocument document, WordSection section, RtfHeaderFooterKind kind) {
        WordHeaderFooterType type = kind switch {
            RtfHeaderFooterKind.FirstHeader or RtfHeaderFooterKind.FirstFooter => WordHeaderFooterType.First,
            RtfHeaderFooterKind.LeftHeader or RtfHeaderFooterKind.LeftFooter => WordHeaderFooterType.Even,
            _ => WordHeaderFooterType.Default
        };
        bool isFooter = kind is RtfHeaderFooterKind.Footer or RtfHeaderFooterKind.FirstFooter or
            RtfHeaderFooterKind.LeftFooter or RtfHeaderFooterKind.RightFooter;
        if (isFooter) {
            WordHeadersAndFooters.AddReference(section, header: false, type);
            return type == WordHeaderFooterType.First ? section.PageSetup.GetFooter(WordHeaderFooterType.First)! :
                type == WordHeaderFooterType.Even ? section.PageSetup.GetFooter(WordHeaderFooterType.Even)! : section.PageSetup.GetFooter(WordHeaderFooterType.Default)!;
        }
        WordHeadersAndFooters.AddReference(section, header: true, type);
        return type == WordHeaderFooterType.First ? section.PageSetup.GetHeader(WordHeaderFooterType.First)! :
            type == WordHeaderFooterType.Even ? section.PageSetup.GetHeader(WordHeaderFooterType.Even)! : section.PageSetup.GetHeader(WordHeaderFooterType.Default)!;
    }
}
