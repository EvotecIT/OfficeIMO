using OfficeIMO.ContentSafety;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfHiddenContentInspectionTests {
    [Fact]
    public void ContentSafetySkipsHiddenLayerReparseWhenDocumentHasNoOptionalContent() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("VISIBLE-CONTENT"))
            .ToBytes();
        int hiddenInspectionCalls = 0;
        PdfReadPage.HiddenOptionalContentInspectionObserverForTesting = () => hiddenInspectionCalls++;

        try {
            OfficeContentSafetyReport report = PdfDocument.Load(pdf).InspectContentSafety();

            Assert.Equal(0, hiddenInspectionCalls);
            Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Contains("Optional-content", StringComparison.Ordinal));
        } finally {
            PdfReadPage.HiddenOptionalContentInspectionObserverForTesting = null;
        }
    }

    [Fact]
    public void ContentSafetySurfacesHiddenLayerTextIncludingHiddenFormContent() {
        byte[] pdf = BuildHiddenOptionalContentPdf();

        string visibleText = PdfDocument.Load(pdf).Read().Text;
        OfficeContentSafetyReport report = PdfDocument.Load(pdf).InspectContentSafety();
        OfficeContentSafetyFinding[] hidden = report.Findings
            .Where(finding => finding.Kind == OfficeContentConcealmentKind.HiddenContainer)
            .ToArray();

        Assert.Contains("VISIBLE-CONTENT", visibleText, StringComparison.Ordinal);
        Assert.DoesNotContain("HIDDEN-PAGE-CONTENT", visibleText, StringComparison.Ordinal);
        Assert.DoesNotContain("HIDDEN-FORM-CONTENT", visibleText, StringComparison.Ordinal);
        Assert.Contains(hidden, finding => finding.TextPreview.Contains("HIDDEN-PAGE-CONTENT", StringComparison.Ordinal));
        Assert.Contains(hidden, finding => finding.TextPreview.Contains("HIDDEN-FORM-CONTENT", StringComparison.Ordinal));
        Assert.All(hidden, finding => Assert.Equal(OfficeContentCleanupCapability.ReportOnly, finding.CleanupCapability));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Contains("default layer configuration", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsUnsupportedOptionalContentViewIntentAsInconclusive() {
        byte[] pdf = BuildHiddenOptionalContentPdf(unsupportedViewIntent: true);

        OfficeContentSafetyReport report = PdfDocument.Load(pdf).InspectContentSafety();

        Assert.DoesNotContain(
            report.Findings,
            finding => finding.Kind == OfficeContentConcealmentKind.HiddenContainer &&
                finding.TextPreview.Contains("HIDDEN-", StringComparison.Ordinal));
        Assert.Contains(
            report.Diagnostics,
            diagnostic => diagnostic.Contains("inconclusive", StringComparison.OrdinalIgnoreCase) &&
                diagnostic.Contains("view intent", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void ContentSafetyExcludesAnnotationsAndFormValuesWhenNonPrimaryContentIsDisabled() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [5 0 R 7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Annot /Subtype /Text /Rect [20 20 40 40] /Contents (HIDDEN-ANNOTATION) /F 2 >>\nendobj",
            "6 0 obj\n<< /FT /Tx /T (HiddenField) /V (HIDDEN-FIELD-VALUE) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [60 20 180 40] /P 3 0 R /F 2 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety(new OfficeContentSafetyOptions { IncludeNonPrimaryContent = false });
        OfficeContentSafetyReport layered = PdfDocument.Load(BuildHiddenOptionalContentPdf()).InspectContentSafety(new OfficeContentSafetyOptions { IncludeNonPrimaryContent = false });

        Assert.DoesNotContain(report.Findings, finding => finding.TextPreview.Contains("HIDDEN-ANNOTATION", StringComparison.Ordinal));
        Assert.DoesNotContain(report.Findings, finding => finding.TextPreview.Contains("HIDDEN-FIELD-VALUE", StringComparison.Ordinal));
        Assert.Contains(
            layered.Findings,
            finding => finding.Kind == OfficeContentConcealmentKind.HiddenContainer &&
                finding.TextPreview.Contains("HIDDEN-PAGE-CONTENT", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetySurfacesHiddenAnnotationAndWidgetValues() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [5 0 R 7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Annot /Subtype /Text /Rect [20 20 40 40] /Contents (HIDDEN-ANNOTATION) /F 2 >>\nendobj",
            "6 0 obj\n<< /FT /Tx /T (HiddenField) /V (HIDDEN-FIELD-VALUE) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [60 20 180 40] /P 3 0 R /F 2 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("HIDDEN-ANNOTATION", StringComparison.Ordinal));
        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("HIDDEN-FIELD-VALUE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetySurfacesRichContentsFromHiddenNonFreeTextMarkup() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 6 0 R >> >> /Contents 4 0 R /Annots [5 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Annot /Subtype /Text /Rect [20 20 40 40] /Contents (PLAIN-COMMENT) /RC (<body>RICH-TEXT-ANNOTATION-SECRET</body>) /F 2 >>\nendobj",
            "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 7 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("RICH-TEXT-ANNOTATION-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyDoesNotClassifyValueAsHiddenWhenAnotherWidgetIsVisible() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 9 0 R >> >> /Contents 4 0 R /Annots [7 0 R 8 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Tx /T (SharedField) /V (VISIBLE-SHARED-VALUE) /Kids [7 0 R 8 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 100 40] /P 3 0 R /F 2 >>\nendobj",
            "8 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [120 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "9 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 10 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("VISIBLE-SHARED-VALUE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsZeroAreaWidgetAsConcealed() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Tx /T (ZeroAreaField) /V (ZERO-AREA-SECRET) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 20 40] /P 3 0 R /F 4 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("ZERO-AREA-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsButtonValueWithoutMatchingAppearanceStateAsConcealed() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Btn /T (MismatchedButton) /V /SECRET /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 80 40] /P 3 0 R /F 4 /AS /Off /AP << /N << /Off 8 0 R /SECRET 9 0 R >> >> >>\nendobj",
            StreamObject(8, "/Type /XObject /Subtype /Form /BBox [0 0 60 20]", string.Empty),
            StreamObject(9, "/Type /XObject /Subtype /Form /BBox [0 0 60 20]", string.Empty),
            "trailer\n<< /Root 1 0 R /Size 10 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("SECRET", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("/NeedAppearances false", null, true)]
    [InlineData("", null, true)]
    [InlineData("/NeedAppearances false", "BT /F1 10 Tf 2 4 Td (PUBLIC-STALE-VALUE) Tj ET", true)]
    [InlineData("", "BT /F1 10 Tf 2 4 Td (CURRENT-SECRET-VALUE) Tj ET", false)]
    [InlineData("/NeedAppearances false", "BT /F1 10 Tf 2 4 Td 3 Tr (CURRENT-SECRET-VALUE) Tj ET", true)]
    [InlineData("/NeedAppearances false", "q /GS0 gs BT /F1 10 Tf 2 4 Td (CURRENT-SECRET-VALUE) Tj ET Q", true)]
    [InlineData("/NeedAppearances false", "BT /F1 0.5 Tf 2 4 Td (CURRENT-SECRET-VALUE) Tj ET", true)]
    [InlineData("/NeedAppearances false", "BT /F1 10 Tf 500 500 Td (CURRENT-SECRET-VALUE) Tj ET", true)]
    public void ContentSafetyRequiresCurrentTextWidgetAppearanceEvidence(string needAppearancesEntry, string? appearanceContent, bool shouldBeConcealed) {
        string appearanceEntry = appearanceContent is null ? string.Empty : " /AP << /N 8 0 R >>";
        var objects = new List<string> {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << " + needAppearancesEntry + " /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /FT /Tx /T (StaleField) /V (CURRENT-SECRET-VALUE) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 220 40] /P 3 0 R /F 4" + appearanceEntry + " >>\nendobj"
        };
        if (appearanceContent is not null) {
            objects.Add(StreamObject(8, "/Type /XObject /Subtype /Form /BBox [0 0 200 20] /Resources << /Font << /F1 5 0 R >> /ExtGState << /GS0 << /ca 0 >> >> >>", appearanceContent));
        }
        objects.Add("trailer\n<< /Root 1 0 R /Size " + (appearanceContent is null ? "8" : "9") + " >>");
        objects.Add("%%EOF");

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(string.Join("\n", objects))).InspectContentSafety();

        bool concealed = report.Findings.Any(finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("CURRENT-SECRET-VALUE", StringComparison.Ordinal));
        Assert.Equal(shouldBeConcealed, concealed);
    }

    [Theory]
    [InlineData("", "", true)]
    [InlineData("/AP << /N << /Off 8 0 R >> >>", "q 0 0 40 40 re f Q", true)]
    [InlineData("/AP << /N << /On 8 0 R /Off 9 0 R >> >>", "q Q", true)]
    [InlineData("/AP << /N << /On 8 0 R /Off 9 0 R >> >>", "0 0 0 0 re f", true)]
    [InlineData("/AP << /N << /On 8 0 R /Off 9 0 R >> >>", "/Missing Do", true)]
    [InlineData("/AP << /N << /On 8 0 R /Off 9 0 R >> >>", "0 0 1 1 re W n 20 20 10 10 re f", true)]
    [InlineData("/AP << /N << /On 8 0 R /Off 9 0 R >> >>", "q 0 0 40 40 re f Q", false)]
    public void ContentSafetyRequiresSelectedButtonAppearanceEvidence(
        string appearanceEntry,
        string selectedAppearanceContent,
        bool shouldBeConcealed) {
        var objects = new List<string> {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances false /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Btn /T (Approval) /V /On /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 60 60] /P 3 0 R /F 4 /AS /On " + appearanceEntry + " >>\nendobj"
        };
        if (appearanceEntry.Length > 0) {
            objects.Add(StreamObject(8, "/Type /XObject /Subtype /Form /BBox [0 0 40 40]", selectedAppearanceContent));
            objects.Add(StreamObject(9, "/Type /XObject /Subtype /Form /BBox [0 0 40 40]", string.Empty));
        }
        objects.Add("trailer\n<< /Root 1 0 R /Size 10 >>");
        objects.Add("%%EOF");

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(string.Join("\n", objects))).InspectContentSafety();

        bool concealed = report.Findings.Any(finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("On", StringComparison.Ordinal));
        Assert.Equal(shouldBeConcealed, concealed);
    }

    [Fact]
    public void ContentSafetyBudgetsButtonAppearanceByWidgetArea() {
        const int widgetCount = 25;
        string fields = string.Join(" ", Enumerable.Range(6, widgetCount).Select(number => number + " 0 R"));
        string annotations = string.Join(" ", Enumerable.Range(31, widgetCount).Select(number => number + " 0 R"));
        var objects = new List<string> {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances false /Fields [" + fields + "] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [" + annotations + "] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty)
        };
        for (int index = 0; index < widgetCount; index++) {
            int field = 6 + index;
            int widget = 31 + index;
            objects.Add(field + " 0 obj\n<< /FT /Btn /T (Button" + index + ") /V /On /Kids [" + widget + " 0 R] >>\nendobj");
            objects.Add(widget + " 0 obj\n<< /Type /Annot /Subtype /Widget /Parent " + field +
                " 0 R /Rect [20 20 40 40] /P 3 0 R /F 4 /AS /On /AP << /N << /On 80 0 R >> >> >>\nendobj");
        }
        objects.Add(StreamObject(80, "/Type /XObject /Subtype /Form /BBox [0 0 20 20]", "0 0 20 20 re f"));
        objects.Add("trailer\n<< /Root 1 0 R /Size 81 >>");
        objects.Add("%%EOF");

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(string.Join("\n", objects))).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyUsesCeilingSafeRasterScaleForButtonAppearance() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 1200 1200] /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Btn /T (Approval) /V /On /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [0 0 1000.1 999.9] /P 3 0 R /F 4 /AS /On /AP << /N << /On 8 0 R >> >> >>\nendobj",
            StreamObject(8, "/Type /XObject /Subtype /Form /BBox [0 0 1000.1 999.9]", "0 0 1000.1 999.9 re f"),
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetySharesType3GlyphLimitAcrossButtonAppearances() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R 9 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [7 0 R 10 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Btn /T (First) /V /On /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 60 60] /P 3 0 R /F 4 /AS /On /AP << /N << /On 8 0 R >> >> >>\nendobj",
            StreamObject(8, "/Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << /Font << /FType3 11 0 R >> >>", "BT /FType3 18 Tf 10 10 Td (A) Tj ET"),
            "9 0 obj\n<< /FT /Btn /T (Second) /V /On /Kids [10 0 R] >>\nendobj",
            "10 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 9 0 R /Rect [80 20 120 60] /P 3 0 R /F 4 /AS /On /AP << /N << /On 8 0 R >> >> >>\nendobj",
            "11 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 12 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj",
            StreamObject(12, string.Empty, "500 0 d0 0 0 500 700 re f"),
            "trailer\n<< /Root 1 0 R /Size 13 >>",
            "%%EOF"
        });
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 1 }
        };

        OfficeLimitExceededException failure = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(Encoding.ASCII.GetBytes(pdf), readOptions).InspectContentSafety());

        Assert.Equal(nameof(PdfReadLimits.MaxType3GlyphInvocationsPerPage), failure.LimitName);
        Assert.Equal(2, failure.Actual);
    }

    [Fact]
    public void ContentSafetyTreatsUnsupportedButtonImageCodecAsInconclusive() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Btn /T (Approval) /V /On /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 60 60] /P 3 0 R /F 4 /AS /On /AP << /N << /On 8 0 R >> >> >>\nendobj",
            StreamObject(8, "/Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << /XObject << /Im 9 0 R >> >>", "q 40 0 0 40 0 0 cm /Im Do Q"),
            StreamObject(9, "/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode", "unsupported"),
            "trailer\n<< /Root 1 0 R /Size 10 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenWidgetValue", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetySharesAppearanceDecodeBudgetAcrossWidgetsOnOnePage() {
        string oversizedPairMember = new string(' ', 700);
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances false /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [7 0 R 8 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Tx /T (Shared) /V (CURRENT) /Kids [7 0 R 8 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 100 40] /P 3 0 R /F 4 /AP << /N 9 0 R >> >>\nendobj",
            "8 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [120 20 220 40] /P 3 0 R /F 4 /AP << /N 10 0 R >> >>\nendobj",
            StreamObject(9, "/Type /XObject /Subtype /Form /BBox [0 0 80 20]", oversizedPairMember),
            StreamObject(10, "/Type /XObject /Subtype /Form /BBox [0 0 100 20]", oversizedPairMember),
            "trailer\n<< /Root 1 0 R /Size 11 >>",
            "%%EOF"
        });
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPageContentBytes = 1024 }
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDocument.Load(Encoding.ASCII.GetBytes(pdf), readOptions).InspectContentSafety());

        Assert.Equal(nameof(PdfReadLimits.MaxPageContentBytes), exception.LimitName);
    }

    [Fact]
    public void ContentSafetySurfacesChoiceExportValueBehindDisplayText() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Ch /T (ChoiceField) /V (SECRET-CODE) /Opt [[(SECRET-CODE) (Public label)]] /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenChoiceExportValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("SECRET-CODE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetySurfacesIndependentRichFormValue() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Tx /Ff 33554432 /T (RichField) /V (Public value) /RV (<body><p>RICH-SECRET</p></body>) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        byte[] bytes = Encoding.ASCII.GetBytes(pdf);
        PdfFormField field = Assert.Single(PdfReadDocument.Open(bytes).FormFields);
        OfficeContentSafetyReport report = PdfDocument.Load(bytes).InspectContentSafety();

        Assert.True(field.HasRichValue);
        Assert.Contains("RICH-SECRET", field.RichValuePlainText, StringComparison.Ordinal);
        Assert.Contains(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenRichValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("RICH-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyDoesNotClassifyEquivalentRichFormValueAsHidden() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "6 0 obj\n<< /FT /Tx /Ff 33554432 /T (RichField) /V (Public value) /RV (<body><p>Public value</p></body>) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 8 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Location.EndsWith("/HiddenRichValue", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsOffPageAnnotationAsConcealed() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /CropBox [10 20 210 140] /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [5 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "5 0 obj\n<< /Type /Annot /Subtype /Text /Rect [220 30 235 45] /Contents (OFF-PAGE-SECRET) /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 6 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.Contains("/HiddenAnnotation[", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("OFF-PAGE-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsZeroAreaAnnotationAsConcealed() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [5 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "5 0 obj\n<< /Type /Annot /Subtype /Text /Rect [20 20 20 40] /Contents (ZERO-AREA-ANNOTATION-SECRET) /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 6 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.Contains("/HiddenAnnotation[", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("ZERO-AREA-ANNOTATION-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsZeroOpacityAnnotationAsConcealed() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [5 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "5 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [20 20 180 60] /CA 0 /Contents (TRANSPARENT-ANNOTATION-SECRET) >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 6 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.Contains("/HiddenAnnotation[", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("TRANSPARENT-ANNOTATION-SECRET", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("")]
    [InlineData("/Rect [20 20 invalid 40]")]
    public void ContentSafetyTreatsAnnotationWithoutReadableRectangleAsConcealed(string rectangleEntry) {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R /Annots [5 0 R] >>\nendobj",
            StreamObject(4, string.Empty, string.Empty),
            "5 0 obj\n<< /Type /Annot /Subtype /FreeText " + rectangleEntry + " /Contents (UNPLACED-ANNOTATION-SECRET) /RC (<body>UNPLACED-RICH-SECRET</body>) >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 6 >>",
            "%%EOF"
        });
        byte[] source = Encoding.ASCII.GetBytes(pdf);

        OfficeContentSafetyReport report = PdfDocument.Load(source).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Location.Contains("/HiddenAnnotation[", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("UNPLACED-ANNOTATION-SECRET", StringComparison.Ordinal));
        Assert.Contains(report.Findings, finding =>
            finding.Location.Contains("/HiddenAnnotation[", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("UNPLACED-RICH-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetySurfacesDistinctStoredDefaultBehindVisibleCurrentValue() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Tx /T (VisibleField) /V (PUBLIC-CURRENT-VALUE) /DV (SENSITIVE-RESET-DEFAULT) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.Location.EndsWith("/HiddenWidgetDefaultValue", StringComparison.Ordinal) &&
            finding.TextPreview.Contains("SENSITIVE-RESET-DEFAULT", StringComparison.Ordinal));
        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("PUBLIC-CURRENT-VALUE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyDoesNotClassifySoleDefaultAsHiddenWhenItsWidgetIsVisible() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 8 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Tx /T (DefaultOnlyField) /DV (VISIBLE-INITIAL-DEFAULT) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("VISIBLE-INITIAL-DEFAULT", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("7 0 R 8 0 R")]
    [InlineData("8 0 R 7 0 R")]
    public void ContentSafetyReportsInheritedDefaultIndependentlyOfTerminalFieldOrder(string childReferences) {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 11 0 R >> >> /Contents 4 0 R /Annots [9 0 R 10 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Tx /T (Shared) /DV (INHERITED-SECRET-DEFAULT) /Kids [" + childReferences + "] >>\nendobj",
            "7 0 obj\n<< /T (HiddenChild) /Kids [9 0 R] >>\nendobj",
            "8 0 obj\n<< /T (VisibleChild) /V (PUBLIC-CURRENT-VALUE) /Kids [10 0 R] >>\nendobj",
            "9 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 7 0 R /Rect [20 20 100 40] /P 3 0 R /F 2 >>\nendobj",
            "10 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [120 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "11 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 12 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        OfficeContentSafetyFinding finding = Assert.Single(report.Findings, item =>
            item.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            item.TextPreview.Contains("INHERITED-SECRET-DEFAULT", StringComparison.Ordinal));
        Assert.EndsWith("/HiddenWidgetDefaultValue", finding.Location, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Findings, item =>
            item.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            item.TextPreview.Contains("PUBLIC-CURRENT-VALUE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyReportsInheritedDefaultWhenVisibleSiblingExplicitlySelectsNoValues() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 11 0 R >> >> /Contents 4 0 R /Annots [9 0 R 10 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "6 0 obj\n<< /FT /Ch /Ff 2097152 /T (Shared) /DV [(INHERITED-SECRET-DEFAULT)] /Kids [7 0 R 8 0 R] >>\nendobj",
            "7 0 obj\n<< /T (HiddenChild) /Kids [9 0 R] >>\nendobj",
            "8 0 obj\n<< /T (VisibleChild) /V [] /Kids [10 0 R] >>\nendobj",
            "9 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 7 0 R /Rect [20 20 100 40] /P 3 0 R /F 2 >>\nendobj",
            "10 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [120 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "11 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 12 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        OfficeContentSafetyFinding finding = Assert.Single(report.Findings, item =>
            item.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            item.TextPreview.Contains("INHERITED-SECRET-DEFAULT", StringComparison.Ordinal));
        Assert.EndsWith("/HiddenWidgetDefaultValue", finding.Location, StringComparison.Ordinal);
    }

    [Fact]
    public void ContentSafetySurfacesWidgetlessFieldValues() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /FT /Tx /T (DataOnlyField) /V (WIDGETLESS-SECRET) /DV (WIDGETLESS-DEFAULT) >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 7 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding => finding.TextPreview.Contains("WIDGETLESS-SECRET", StringComparison.Ordinal));
        Assert.Contains(report.Findings, finding => finding.TextPreview.Contains("WIDGETLESS-DEFAULT", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsWidgetMissingFromPageAnnotationsAsConcealed() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /FT /Tx /T (DetachedWidgetField) /V (DETACHED-WIDGET-SECRET) /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 120 40] /P 3 0 R /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 8 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("DETACHED-WIDGET-SECRET", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyAggregatesVisibilityAcrossTerminalFieldsSharingInheritedValue() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /Annots [9 0 R 10 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /FT /Tx /T (Shared) /V (INHERITED-SHARED-VALUE) /Kids [7 0 R 8 0 R] >>\nendobj",
            "7 0 obj\n<< /T (HiddenChild) /Kids [9 0 R] >>\nendobj",
            "8 0 obj\n<< /T (VisibleChild) /Kids [10 0 R] >>\nendobj",
            "9 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 7 0 R /Rect [20 20 100 40] /P 3 0 R /F 2 >>\nendobj",
            "10 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [120 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 11 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("INHERITED-SHARED-VALUE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyAggregatesVisibilityAcrossDirectValueOwnerChildren() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [<< /FT /Tx /T (Shared) /V (DIRECT-OWNER-VALUE) /Kids [7 0 R 8 0 R] >>] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /Annots [9 0 R 10 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "7 0 obj\n<< /T (HiddenChild) /Kids [9 0 R] >>\nendobj",
            "8 0 obj\n<< /T (VisibleChild) /Kids [10 0 R] >>\nendobj",
            "9 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 7 0 R /Rect [20 20 100 40] /P 3 0 R /F 2 >>\nendobj",
            "10 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [120 20 220 40] /P 3 0 R /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 11 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.DoesNotContain(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("DIRECT-OWNER-VALUE", StringComparison.Ordinal));
    }

    [Fact]
    public void ContentSafetyTreatsPasswordWidgetValueAsConcealed() {
        byte[] pdf = BuildSingleWidgetFieldPdf(
            fieldEntries: "/FT /Tx /Ff 8192 /T (PasswordField) /V (PASSWORD-SECRET)",
            widgetRectangle: "20 20 220 40");

        OfficeContentSafetyReport report = PdfDocument.Load(pdf).InspectContentSafety();

        Assert.Contains(report.Findings, finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("PASSWORD-SECRET", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("260 20 320 40", true)]
    [InlineData("-80 20 0 40", true)]
    [InlineData("-20 20 20 40", false)]
    public void ContentSafetyUsesPageIntersectionForWidgetVisibility(string widgetRectangle, bool shouldBeConcealed) {
        byte[] pdf = BuildSingleWidgetFieldPdf(
            fieldEntries: "/FT /Tx /T (PositionedField) /V (POSITIONED-VALUE)",
            widgetRectangle);

        OfficeContentSafetyReport report = PdfDocument.Load(pdf).InspectContentSafety();
        bool concealed = report.Findings.Any(finding =>
            finding.Kind == OfficeContentConcealmentKind.HiddenByProperty &&
            finding.TextPreview.Contains("POSITIONED-VALUE", StringComparison.Ordinal));

        Assert.Equal(shouldBeConcealed, concealed);
    }

    [Fact]
    public void ContentSafetySurfacesOptionalContentAnnotationPayloadsAndDefaultWidgetValues() {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [8 0 R] >> /OCProperties << /OCGs [6 0 R] /D << /BaseState /ON /OFF [6 0 R] >> >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /Annots [7 0 R 9 0 R 11 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /Type /OCG /Name (Hidden annotations) >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [20 20 80 50] /OC 6 0 R /RC (<body>RICH-OPTIONAL-SECRET</body>) /Contents (PLAIN-OPTIONAL-SECRET) /F 4 >>\nendobj",
            "8 0 obj\n<< /FT /Tx /T (DefaultHiddenField) /DV (DEFAULT-HIDDEN-FIELD) /Kids [9 0 R] >>\nendobj",
            "9 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 8 0 R /Rect [90 20 210 50] /P 3 0 R /OC 6 0 R /F 4 >>\nendobj",
            "10 0 obj\n<< /Type /OCMD /OCGs [6 0 R] /P /AllOn >>\nendobj",
            "11 0 obj\n<< /Type /Annot /Subtype /Text /Rect [20 70 40 90] /OC 10 0 R /Contents (MEMBERSHIP-OPTIONAL-SECRET) /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 12 >>",
            "%%EOF"
        });

        OfficeContentSafetyReport report = PdfDocument.Load(Encoding.ASCII.GetBytes(pdf)).InspectContentSafety();

        Assert.Contains(report.Findings, finding => finding.TextPreview.Contains("RICH-OPTIONAL-SECRET", StringComparison.Ordinal));
        Assert.Contains(report.Findings, finding => finding.TextPreview.Contains("PLAIN-OPTIONAL-SECRET", StringComparison.Ordinal));
        Assert.Contains(report.Findings, finding => finding.TextPreview.Contains("MEMBERSHIP-OPTIONAL-SECRET", StringComparison.Ordinal));
        Assert.Contains(report.Findings, finding => finding.TextPreview.Contains("DEFAULT-HIDDEN-FIELD", StringComparison.Ordinal));
        Assert.All(
            report.Findings.Where(finding => finding.Kind == OfficeContentConcealmentKind.HiddenByProperty),
            finding => Assert.Equal(OfficeContentCleanupCapability.ReportOnly, finding.CleanupCapability));
    }

    private static byte[] BuildHiddenOptionalContentPdf(bool unsupportedViewIntent = false) {
        const string pageContent = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET\n/OC /Hidden BDC BT /F1 12 Tf 20 100 Td (HIDDEN-PAGE-CONTENT) Tj ET EMC\n/OuterForm Do";
        const string outerFormContent = "/HiddenForm Do";
        const string formContent = "BT /F1 12 Tf 20 60 Td (HIDDEN-FORM-CONTENT) Tj ET";
        string pageStream = StreamObject(4, string.Empty, pageContent);
        string outerFormStream = StreamObject(
            7,
            "/Type /XObject /Subtype /Form /BBox [0 0 240 180] /Resources << /XObject << /HiddenForm 8 0 R >> >>",
            outerFormContent);
        string hiddenFormStream = StreamObject(
            8,
            "/Type /XObject /Subtype /Form /BBox [0 0 240 180] /OC 6 0 R /Resources << /Font << /F1 5 0 R >> >>",
            formContent);
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [6 0 R] /D << /BaseState /ON /OFF [6 0 R] >> >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> /Properties << /Hidden 6 0 R >> /XObject << /OuterForm 7 0 R >> >> /Contents 4 0 R >>\nendobj",
            pageStream,
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /Type /OCG /Name (Hidden layer)" + (unsupportedViewIntent ? " /Intent /Design" : string.Empty) + " >>\nendobj",
            outerFormStream,
            hiddenFormStream,
            "trailer\n<< /Root 1 0 R /Size 9 >>",
            "%%EOF"
        });
        return Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildSingleWidgetFieldPdf(string fieldEntries, string widgetRectangle) {
        const string content = "BT /F1 12 Tf 20 150 Td (VISIBLE-CONTENT) Tj ET";
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /NeedAppearances true /Fields [6 0 R] >> >>\nendobj",
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj",
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /Annots [7 0 R] >>\nendobj",
            StreamObject(4, string.Empty, content),
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< " + fieldEntries + " /Kids [7 0 R] >>\nendobj",
            "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [" + widgetRectangle + "] /P 3 0 R /F 4 >>\nendobj",
            "trailer\n<< /Root 1 0 R /Size 8 >>",
            "%%EOF"
        });
        return Encoding.ASCII.GetBytes(pdf);
    }

    private static string StreamObject(int objectNumber, string dictionaryEntries, string content) {
        int length = Encoding.ASCII.GetByteCount(content);
        string entries = string.IsNullOrWhiteSpace(dictionaryEntries) ? string.Empty : dictionaryEntries + " ";
        return objectNumber + " 0 obj\n<< " + entries + "/Length " + length + " >>\nstream\n" + content + "\nendstream\nendobj";
    }
}
