using OfficeIMO.Rtf.Writing;

namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
    /// <summary>Reports frame formatting that the bridge replaces with ordinary paragraph flow.</summary>
    private static void AddRtfParagraphFrameDiagnostics(RtfDocument document, RtfConversionReport report) {
        int count = RtfDocumentWriter.EnumerateParagraphs(document)
            .Count(paragraph => document.GetParagraphFormatting(paragraph).Frame.HasAnyValue);
        if (count == 0) return;
        report.Add(OfficeDiagnosticSeverity.Warning, "RtfWordParagraphFramesFlattened",
            "RTF paragraph frames are converted to ordinary Word paragraph flow; frame positioning, dimensions and wrapping are not preserved.",
            RtfConversionAction.Flattened, feature: "paragraph-frame", count: count);
    }

    /// <summary>Reports unsupported Word paragraph layout metadata once per source element.</summary>
    private static void AddWordParagraphLayoutDiagnostics(WordDocument document,
        IEnumerable<WordStoryRootCandidate> storyRoots, RtfConversionReport report) {
        var elements = new HashSet<OfficeXmlNode>();
        foreach (WordStoryRootCandidate story in storyRoots) {
            foreach (OfficeXmlNode paragraph in story.Root.ModelDescendants("p")) {
                OfficeXmlNode properties = paragraph.ModelChild("pPr");
                if (properties.Exists) elements.Add(properties);
            }
        }
        OfficeXmlNode styles = document.StylesNode();
        if (styles.Exists) {
            OfficeXmlNode defaults = styles.ModelChild("docDefaults").ModelChild("pPrDefault").ModelChild("pPr");
            if (defaults.Exists) {
                elements.Add(defaults);
            }
            foreach (OfficeXmlNode style in styles.ModelChildren("style")) {
                OfficeXmlNode properties = style.ModelChild("pPr");
                if (properties.Exists) elements.Add(properties);
            }
        }
        int frames = elements.Count(properties => properties.ModelChild("framePr").Exists);
        if (frames > 0) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfParagraphFramesFlattened",
            "Word paragraph frame formatting is not represented by the RTF bridge; paragraph text remains in ordinary flow.",
            RtfConversionAction.Flattened, feature: "paragraph-frame", count: frames);
        int negativeTabs = elements.Sum(properties => properties.ModelChild("tabs")
            .ModelChildren("tab").Count(tab => tab.WVal() != "clear" && WordXml.ParseInt32(tab.WAttr("pos")) < 0));
        if (negativeTabs > 0) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfNegativeTabsOmitted",
            "Word tab stops to the left of the paragraph margin have no representation in the RTF bridge and are omitted.",
            RtfConversionAction.Omitted, feature: "tab-negative", count: negativeTabs);
        OfficeXmlNode numbering = document.NumberingNode();
        int pictureBullets = numbering.IsNone ? 0 : numbering.ModelChildren("abstractNum")
            .Sum(list => list.ModelChildren("lvl").Count(level => level.ModelChild("lvlPicBulletId").Exists));
        if (pictureBullets > 0) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfPictureBulletsFlattened",
            "Word picture bullets are written to RTF as their text character.",
            RtfConversionAction.Flattened, feature: "list-picture", count: pictureBullets);
    }
}
