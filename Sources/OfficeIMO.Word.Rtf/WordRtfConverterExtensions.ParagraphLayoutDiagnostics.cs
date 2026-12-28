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
        var colorNotes = new Dictionary<int, string>();
        IReadOnlyDictionary<int, (RtfImage Picture, int Index)> pictures = ReadWordPictureBullets(document, colorNotes);
        int?[] bullets = numbering.IsNone ? Array.Empty<int?>() : numbering.ModelChildren("abstractNum")
            .Concat(numbering.ModelChildren("num").SelectMany(instance => instance.ModelChildren("lvlOverride")))
            .SelectMany(list => list.ModelChildren("lvl")).Select(level => level.ModelChild("lvlPicBulletId")).Where(bullet => bullet.Exists)
            .Select(bullet => WordXml.ParseInt32(bullet.WVal())).ToArray();
        foreach (IGrouping<string, int?> notes in bullets.Where(id => id is int known && colorNotes.ContainsKey(known)).GroupBy(id => colorNotes[id!.Value])) {
            report.Add(OfficeDiagnosticSeverity.Warning, global::OfficeIMO.OfficeDiagnosticCodes.ContentApproximated, notes.Key,
                RtfConversionAction.Flattened, feature: "list-picture", count: notes.Count());
        }
        int pictureBullets = bullets.Count(id => !(id is int known && pictures.ContainsKey(known)));
        if (pictureBullets > 0) report.Add(OfficeDiagnosticSeverity.Warning, "WordRtfPictureBulletsFlattened",
            "Word picture bullets whose picture is missing, too large or has a format RTF does not store are written as their text character.",
            RtfConversionAction.Flattened, feature: "list-picture", count: pictureBullets);
    }
}
