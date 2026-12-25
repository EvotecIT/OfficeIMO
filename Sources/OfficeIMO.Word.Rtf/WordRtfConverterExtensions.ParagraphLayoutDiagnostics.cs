namespace OfficeIMO.Word.Rtf;

public static partial class WordRtfConverterExtensions {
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
                if (defaults.ModelChild("framePr").Exists) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfParagraphFramesFlattened",
                    "A Word frame that the document defaults give to every paragraph is not written to RTF; the text stays in ordinary flow.",
                    RtfConversionAction.Flattened, feature: "paragraph-frame", count: 1);
            }
            foreach (OfficeXmlNode style in styles.ModelChildren("style")) {
                OfficeXmlNode properties = style.ModelChild("pPr");
                if (properties.Exists) elements.Add(properties);
            }
        }
        int negativeTabs = elements.Sum(properties => properties.ModelChild("tabs")
            .ModelChildren("tab").Count(tab => tab.WVal() != "clear" && WordXml.ParseInt32(tab.WAttr("pos")) < 0));
        if (negativeTabs > 0) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfNegativeTabsOmitted",
            "Word tab stops to the left of the paragraph margin have no representation in the RTF bridge and are omitted.",
            RtfConversionAction.Omitted, feature: "tab-negative", count: negativeTabs);
        OfficeXmlNode numbering = document.NumberingNode();
        IReadOnlyDictionary<int, (RtfImage Picture, int Index)> pictures = ReadWordPictureBullets(document);
        int pictureBullets = numbering.IsNone ? 0 : numbering.ModelChildren("abstractNum")
            .Concat(numbering.ModelChildren("num").SelectMany(instance => instance.ModelChildren("lvlOverride")))
            .Sum(list => list.ModelChildren("lvl").Count(level => level.ModelChild("lvlPicBulletId") is { Exists: true } bullet &&
                !(WordXml.ParseInt32(bullet.WVal()) is int id && pictures.ContainsKey(id))));
        if (pictureBullets > 0) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfPictureBulletsFlattened",
            "Word picture bullets whose picture is missing, too large or has a format RTF does not store are written as their text character.",
            RtfConversionAction.Flattened, feature: "list-picture", count: pictureBullets);
    }
}
