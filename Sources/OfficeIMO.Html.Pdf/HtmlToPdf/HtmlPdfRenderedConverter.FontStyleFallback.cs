using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private static HtmlTextFaceMetrics? ResolveStandardFaceMetrics(PdfCore.PdfCreateOptions options,
        string family, string text, double size, bool bold, bool italic) {
        PdfCore.PdfStandardFont slot = PdfCore.PdfStandardFontMapper.GetStyledFont(MapStandardFont(family), bold, italic);
        if (options.TryGetEmbeddedStandardFontProgram(slot, out PdfCore.PdfTrueTypeFontProgram? trueType)
            && trueType != null && PdfCore.PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, trueType).Count == 0) {
            return FromMetrics(trueType.LineMetrics, trueType.GetAscender(size), trueType.GetDescender(size));
        }
        if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(slot, out PdfCore.PdfOpenTypeCffFontProgram? cff)
            && cff != null && PdfCore.PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, cff).Count == 0) {
            return FromMetrics(cff.LineMetrics, cff.GetAscender(size), cff.GetDescender(size));
        }
        return null;

        HtmlTextFaceMetrics FromMetrics(OfficeOpenTypeLineMetrics? metrics, double fallbackAscent, double fallbackDescent) {
            double ascent = metrics?.HheaAscentRatio * size ?? fallbackAscent;
            double descent = metrics?.HheaDescentRatio * size ?? fallbackDescent;
            double gap = metrics?.HheaLineGapRatio * size ?? 0D;
            return new HtmlTextFaceMetrics(ascent + descent, ascent, ascent + descent + gap);
        }
    }

    private readonly struct NamedFaceStyleRun {
        internal NamedFaceStyleRun(string text, bool bold, bool italic, bool covered) {
            Text = text;
            Bold = bold;
            Italic = italic;
            Covered = covered;
        }

        internal string Text { get; }
        internal bool Bold { get; }
        internal bool Italic { get; }
        internal bool Covered { get; }
    }

    // The order in which a family's faces stand in for the requested one, for regular, bold, italic and bold italic.
    private static readonly OfficeFontStyle[][] FaceStylePreferences = [
        OrderFaceStyles(OfficeFontStyle.Regular), OrderFaceStyles(OfficeFontStyle.Bold),
        OrderFaceStyles(OfficeFontStyle.Italic), OrderFaceStyles(OfficeFontStyle.Bold | OfficeFontStyle.Italic)
    ];

    private static OfficeFontStyle[] OrderFaceStyles(OfficeFontStyle requested) {
        OfficeFontStyle[] styles = [OfficeFontStyle.Regular, OfficeFontStyle.Bold,
            OfficeFontStyle.Italic, OfficeFontStyle.Bold | OfficeFontStyle.Italic];
        Array.Sort(styles, (left, right) => OfficeFontFaceCollection.CompareFaceDescriptors(
            OfficeFontFaceDescriptor.FromStyle(left), OfficeFontFaceDescriptor.FromStyle(right),
            OfficeFontFaceDescriptor.FromStyle(requested)));
        return styles;
    }

    private static int FaceIndex(bool bold, bool italic) => (bold ? 1 : 0) + (italic ? 2 : 0);

    /// <summary>Asks a family's faces about the elements of one text, looking up the program of each face once.</summary>
    private sealed class FamilyFaceCoverage(PdfCore.PdfCreateOptions options, string family) {
        private readonly object?[] _programs = new object?[4];
        private int _resolvedFaces;

        internal bool Covers(string text, OfficeFontStyle style) => ResolveProgram(style) is object program && FontProgramCoversText(program, text);

        /// <summary>Whether some face covers the text. Faces that share a program, as missing bold or italic ones do, are asked once.</summary>
        internal bool AnyCovers(string text, OfficeFontStyle[] styles) {
            for (int index = 0; index < styles.Length; index++) {
                if (ResolveProgram(styles[index]) is not object program) continue;
                bool asked = false;
                for (int earlier = 0; earlier < index && !asked; earlier++) asked = ReferenceEquals(ResolveProgram(styles[earlier]), program);
                if (!asked && FontProgramCoversText(program, text)) return true;
            }
            return false;
        }

        private object? ResolveProgram(OfficeFontStyle style) {
            bool bold = (style & OfficeFontStyle.Bold) != 0;
            bool italic = (style & OfficeFontStyle.Italic) != 0;
            int index = FaceIndex(bold, italic);
            if ((_resolvedFaces & 1 << index) == 0) {
                _programs[index] = ResolveNamedFontProgram(options, family, bold, italic);
                _resolvedFaces |= 1 << index;
            }
            return _programs[index];
        }
    }

    private static IReadOnlyList<NamedFaceStyleRun> PlanNamedFaceStyleRuns(
        string text,
        string family,
        bool bold,
        bool italic,
        PdfCore.PdfCreateOptions options) {
        if (text.Length == 0) return new[] { new NamedFaceStyleRun(text, bold, italic, true) };
        if (NamedFontCoversText(options, family, text, bold, italic)) {
            return new[] { new NamedFaceStyleRun(text, bold, italic, true) };
        }
        if (!options.HasNamedFontFamily(family)) return new[] { new NamedFaceStyleRun(text, bold, italic, false) };

        // Resource policy controls loading new fonts; already registered faces can serve
        // missing glyphs in the same CSS family regardless of their source.
        OfficeFontStyle[] styles = FaceStylePreferences[FaceIndex(bold, italic)];

        var faces = new FamilyFaceCoverage(options, family);
        var result = new List<NamedFaceStyleRun>();
        var current = new StringBuilder();
        bool currentBold = bold;
        bool currentItalic = italic;
        bool currentCovered = false;
        foreach (string element in OfficeTextElements.Split(text)) {
            bool selectedBold = bold;
            bool selectedItalic = italic;
            bool covered = false;
            foreach (OfficeFontStyle style in styles) {
                if (!faces.Covers(element, style)) continue;
                selectedBold = (style & OfficeFontStyle.Bold) != 0;
                selectedItalic = (style & OfficeFontStyle.Italic) != 0;
                covered = true;
                break;
            }
            if (current.Length > 0 && (currentBold != selectedBold || currentItalic != selectedItalic || currentCovered != covered)) {
                result.Add(new NamedFaceStyleRun(current.ToString(), currentBold, currentItalic, currentCovered));
                current.Clear();
            }
            currentBold = selectedBold;
            currentItalic = selectedItalic;
            currentCovered = covered;
            current.Append(element);
        }
        if (current.Length > 0) result.Add(new NamedFaceStyleRun(current.ToString(), currentBold, currentItalic, currentCovered));
        return result;
    }

    private static bool NamedFontCoversTextWithStyleFallback(
        PdfCore.PdfCreateOptions options,
        string family,
        string text,
        bool bold,
        bool italic) {
        if (text.Length == 0) return options.TryResolveNamedFontFace(family, bold, italic, out _);
        // A family that isn't registered has no face to ask.
        if (!options.HasNamedFontFamily(family)) return false;
        var faces = new FamilyFaceCoverage(options, family);
        OfficeFontStyle[] styles = FaceStylePreferences[FaceIndex(bold, italic)];
        // The requested style comes first among its own preferences.
        if (faces.Covers(text, styles[0])) return true;
        // The plan covers the text when some face covers each element, so the first uncovered one decides.
        foreach (string element in OfficeTextElements.Enumerate(text)) {
            if (!faces.AnyCovers(element, styles)) return false;
        }
        return true;
    }

    private static double? MeasureNamedFaceStyledText(
        PdfCore.PdfCreateOptions options,
        string family,
        string text,
        double fontSize,
        bool bold,
        bool italic) {
        if (!options.HasNamedFontFamily(family)) return null;
        double width = 0D;
        foreach (NamedFaceStyleRun run in PlanNamedFaceStyleRuns(text, family, bold, italic, options)) {
            double? measured = PdfCore.PdfWriter.MeasurePositionedText(
                new PdfCore.PdfTextRun(run.Text, bold: run.Bold, italic: run.Italic,
                    fontSize: global::OfficeIMO.OfficeLength.Points(fontSize), fontFamily: family), options);
            if (!measured.HasValue) return null;
            width += measured.Value;
        }
        return width;
    }

    private static HtmlTextFaceMetrics? ResolveNamedFaceMetrics(
        PdfCore.PdfCreateOptions options,
        string family,
        string text,
        double fontSize,
        bool bold,
        bool italic,
        bool allowStyleFallback) {
        IReadOnlyList<NamedFaceStyleRun> runs = allowStyleFallback
            ? PlanNamedFaceStyleRuns(text, family, bold, italic, options)
            : new[] { new NamedFaceStyleRun(text, bold, italic,
                NamedFontCoversText(options, family, text, bold, italic)) };
        var metricsByFace = new List<HtmlTextFaceMetrics>();
        foreach (NamedFaceStyleRun run in runs) {
            if (!run.Covered || !options.TryResolveNamedFontFace(family, run.Bold, run.Italic,
                    out PdfCore.PdfNamedFontFace face)) return null;
            if (options.TryGetNamedFontProgram(face, out PdfCore.PdfTrueTypeFontProgram? trueType)
                && trueType != null) {
                AddMetrics(trueType.LineMetrics, trueType.GetAscender(fontSize), trueType.GetDescender(fontSize));
            } else if (options.TryGetNamedOpenTypeCffFontProgram(face,
                           out PdfCore.PdfOpenTypeCffFontProgram? cff) && cff != null) {
                AddMetrics(cff.LineMetrics, cff.GetAscender(fontSize), cff.GetDescender(fontSize));
            } else {
                return null;
            }
        }
        return HtmlTextFaceMetrics.Combine(metricsByFace);

        void AddMetrics(OfficeOpenTypeLineMetrics? metrics, double fallbackAscent, double fallbackDescent) {
            double faceAscent = metrics?.HheaAscentRatio * fontSize ?? fallbackAscent;
            double faceDescent = metrics?.HheaDescentRatio * fontSize ?? fallbackDescent;
            double gap = metrics?.HheaLineGapRatio * fontSize ?? 0D;
            metricsByFace.Add(new HtmlTextFaceMetrics(faceAscent + faceDescent, faceAscent,
                faceAscent + faceDescent + gap));
        }
    }
}
