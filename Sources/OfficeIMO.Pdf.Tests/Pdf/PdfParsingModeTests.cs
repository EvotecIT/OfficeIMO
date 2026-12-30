using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfParsingModeTests {
    [Fact]
    public void LenientModeReportsAndRecoversIncorrectStreamLength() {
        byte[] pdf = BuildStreamPdf("/Length 999");

        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });

        PdfRepairDiagnostic repair = Assert.Single(document.RepairReport.Diagnostics, item => item.Code == "incorrect-stream-length");
        Assert.Equal(4, repair.ObjectNumber);
        Assert.Contains("declares /Length 999", repair.Message, StringComparison.Ordinal);
        Assert.Contains("Recovered stream text", document.ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void StrictModeRejectsIncorrectStreamLengthWithStableCode() {
        byte[] pdf = BuildStreamPdf("/Length 999");

        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
            PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }));

        Assert.Equal("incorrect-stream-length", exception.Code);
        Assert.Equal("object 4", exception.Item);
    }

    [Fact]
    public void StreamWhoseLengthObjectIsMissingKeepsItsData() {
        PdfReadDocument document = PdfReadDocument.Open(BuildStreamPdf("/Length 99 0 R"));

        Assert.Contains("Recovered stream text", document.ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("q\nendstream Q\n")]
    public void StreamWhoseLengthObjectIsMissingEndsAtItsClosingKeyword(string data) {
        byte[] pdf = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(BuildStreamPdf("/Length 99 0 R", "@")).Replace("@\n", data));

        var (objects, _) = PdfSyntax.ParseObjects(pdf);

        Assert.Equal(data.TrimEnd(), PdfEncoding.Latin1GetString(Assert.IsType<PdfStream>(objects[4].Value).Data));
    }

    [Theory]
    [InlineData("", "", "missing-stream-length")]
    [InlineData("/Length 5", "", "incorrect-stream-length")]
    [InlineData("/Length 5", "0 0 10 10 re f", "incorrect-stream-length")]
    public void StreamWithoutAMatchingLengthEndsAtItsClosingKeywordOrIsRejectedByPolicy(string length, string data, string code) {
        byte[] pdf = PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(BuildStreamPdf(length, "@" + data)).Replace("@" + (data.Length == 0 ? "\n" : ""), string.Empty));

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        Assert.Contains(document.RepairReport.Diagnostics, diagnostic => diagnostic.Code == code);
        Assert.Equal(data, PdfEncoding.Latin1GetString(Assert.IsType<PdfStream>(document.Objects[4].Value).Data));
        Assert.Equal(code, Assert.Throws<OfficeInvalidFileException>(() =>
            PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict })).Code);
    }

    [Fact]
    public void MissingStreamLengthIsReportedOrRejectedByPolicy() {
        byte[] pdf = BuildStreamPdf(string.Empty);

        PdfReadDocument lenient = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });
        OfficeInvalidFileException strict = Assert.Throws<OfficeInvalidFileException>(() =>
            PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }));

        Assert.Contains(lenient.RepairReport.Diagnostics, item => item.Code == "missing-stream-length" && item.ObjectNumber == 4);
        Assert.Equal("missing-stream-length", strict.Code);
    }

    [Fact]
    public void BinaryEndStreamBytesDoNotCreateFalseMissingEndObjectRepair() {
        const string streamData = "prefix endstream\n5 0 obj\nbinary-like suffix";
        byte[] pdf = BuildStreamPdf("/Length " + streamData.Length, streamData);

        PdfReadDocument document = PdfReadDocument.Open(pdf);
        var (objects, _) = PdfSyntax.ParseObjects(pdf);
        PdfStream stream = Assert.IsType<PdfStream>(objects[4].Value);

        Assert.Equal(streamData, PdfEncoding.Latin1GetString(stream.Data));
        Assert.False(objects.ContainsKey(5));
        Assert.DoesNotContain(
            document.RepairReport.Diagnostics,
            diagnostic => diagnostic.Code == "missing-end-object");
    }

    [Fact]
    public void IndirectStreamLength_BoundsObjectLikeBytesInsideValidStream() {
        const string streamData = "prefix endstream\n5 0 obj\nbinary-like suffix";
        byte[] pdf = BuildStreamPdf(
            "/Length 6 0 R",
            streamData,
            "6 0 obj\n" + streamData.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\nendobj");

        var (objects, _) = PdfSyntax.ParseObjects(
            pdf,
            new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient },
            out PdfRepairReport repairReport);

        PdfStream stream = Assert.IsType<PdfStream>(objects[4].Value);
        Assert.Equal(streamData, PdfEncoding.Latin1GetString(stream.Data));
        Assert.False(objects.ContainsKey(5));
        Assert.IsType<PdfNumber>(objects[6].Value);
        Assert.DoesNotContain(
            repairReport.Diagnostics,
            diagnostic => diagnostic.Code == "missing-end-object" ||
                diagnostic.Code == "incorrect-stream-length");
    }

    [Fact]
    public void IndirectStreamLength_IgnoresMatchingScalarBytesInsideLaterStream() {
        const string firstStreamData = "prefix endstream\n5 0 obj\nbinary-like suffix";
        const string laterStreamData = "6 0 obj\n1\nendobj\npayload";
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "4 0 obj\n<< /Length 6 0 R >>\nstream\n" +
            firstStreamData +
            "\nendstream\nendobj\n" +
            "6 0 obj\n" +
            firstStreamData.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            "\nendobj\n" +
            "7 0 obj\n<< /Length " +
            laterStreamData.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            " >>\nstream\n" +
            laterStreamData +
            "\nendstream\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 8 >>\nstartxref\n0\n%%EOF\n");

        var (objects, _) = PdfSyntax.ParseObjects(pdf);

        PdfStream firstStream = Assert.IsType<PdfStream>(objects[4].Value);
        PdfNumber length = Assert.IsType<PdfNumber>(objects[6].Value);
        PdfStream laterStream = Assert.IsType<PdfStream>(objects[7].Value);
        Assert.Equal(firstStreamData, PdfEncoding.Latin1GetString(firstStream.Data));
        Assert.Equal(firstStreamData.Length, length.Value);
        Assert.Equal(laterStreamData, PdfEncoding.Latin1GetString(laterStream.Data));
        Assert.False(objects.ContainsKey(5));
    }

    [Fact]
    public void IndirectStreamLength_ResolvesChainsBeyondFourStreamRanges() {
        const int indirectStreamCount = 6;
        const int firstStreamObject = 10;
        const int firstLengthObject = 100;
        var streamData = new string[indirectStreamCount + 1];
        streamData[0] = "root payload";
        for (int i = 1; i < streamData.Length; i++) {
            streamData[i] =
                (firstLengthObject + i - 1).ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " 0 obj\n1\nendobj\npayload-" +
                i.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        var pdf = new StringBuilder(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n");
        for (int i = 0; i < indirectStreamCount; i++) {
            pdf.Append(firstLengthObject + i)
                .Append(" 0 obj\n")
                .Append(streamData[i].Length)
                .Append("\nendobj\n");
        }

        for (int i = 0; i < streamData.Length; i++) {
            pdf.Append(firstStreamObject + i).Append(" 0 obj\n<< /Length ");
            if (i < indirectStreamCount) {
                pdf.Append(firstLengthObject + i).Append(" 0 R");
            } else {
                pdf.Append(streamData[i].Length);
            }

            pdf.Append(" >>\nstream\n")
                .Append(streamData[i])
                .Append("\nendstream\nendobj\n");
        }

        pdf.Append("trailer\n<< /Root 1 0 R /Size 106 >>\nstartxref\n0\n%%EOF\n");

        var (objects, _) = PdfSyntax.ParseObjects(PdfEncoding.Latin1GetBytes(pdf.ToString()));

        for (int i = 0; i < streamData.Length; i++) {
            PdfStream stream = Assert.IsType<PdfStream>(objects[firstStreamObject + i].Value);
            Assert.Equal(streamData[i], PdfEncoding.Latin1GetString(stream.Data));
        }

        for (int i = 0; i < indirectStreamCount; i++) {
            PdfNumber length = Assert.IsType<PdfNumber>(objects[firstLengthObject + i].Value);
            Assert.Equal(streamData[i].Length, length.Value);
        }
    }

    [Fact]
    public void IndirectStreamLength_IgnoresLimitFailuresFromObjectLikePayloadBytes() {
        const string streamData = "5 0 obj\n<< /A [1 2 3 4 5 6 7 8 9 10] >>\nendobj\npayload";
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "6 0 obj\n" +
            streamData.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            "\nendobj\n" +
            "4 0 obj\n<< /Length 6 0 R >>\nstream\n" +
            streamData +
            "\nendstream\nendobj\n" +
            "trailer\n<< /Size 7 >>\nstartxref\n0\n%%EOF\n");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxTokensPerObject = 8 }
        };

        var (objects, _) = PdfSyntax.ParseObjects(pdf, options);

        PdfStream stream = Assert.IsType<PdfStream>(objects[4].Value);
        Assert.Equal(streamData, PdfEncoding.Latin1GetString(stream.Data));
        Assert.False(objects.ContainsKey(5));
    }

    [Fact]
    public void MissingStreamBoundary_DoesNotConsumeFollowingValidStreamObject() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "4 0 obj\n<< /Length 5 >>\nstream\nabcde\n" +
            "5 0 obj\n<< /Length 2 >>\nstream\nOK\nendstream\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 6 >>\nstartxref\n0\n%%EOF\n");

        var (objects, _) = PdfSyntax.ParseObjects(
            pdf,
            new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient },
            out PdfRepairReport repairReport);

        PdfStream followingStream = Assert.IsType<PdfStream>(objects[5].Value);
        Assert.Equal("OK", PdfEncoding.Latin1GetString(followingStream.Data));
        Assert.Contains(
            repairReport.Diagnostics,
            diagnostic => diagnostic.Code == "missing-end-object" && diagnostic.ObjectNumber == 4);
    }

    [Fact]
    public void MissingEndObjectIsReportedOrRejectedByPolicy() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "3 0 obj\n<< /Producer (unterminated object boundary) >>\n" +
            "trailer\n<< /Root 1 0 R /Size 4 >>\nstartxref\n0\n%%EOF\n");

        PdfReadDocument lenient = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });
        OfficeInvalidFileException strict = Assert.Throws<OfficeInvalidFileException>(() =>
            PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }));

        Assert.Contains(lenient.RepairReport.Diagnostics, item => item.Code == "missing-end-object" && item.ObjectNumber == 3);
        Assert.Equal("missing-end-object", strict.Code);
        Assert.Equal("object 3", strict.Item);
    }

    [Fact]
    public void CleanDocumentHasEmptyRepairReport() {
        byte[] pdf = PdfDocument.Create().Paragraph(p => p.AddText("Clean parse")).ToBytes();

        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict });

        Assert.False(document.RepairReport.HasRepairs);
        Assert.Empty(document.RepairReport.Diagnostics);
    }

    [Fact]
    public void InvalidStartXrefIsExplicitlyRebuiltOrRejectedByPolicy() {
        byte[] clean = PdfDocument.Create().Paragraph(p => p.AddText("Cross-reference recovery")).ToBytes();
        byte[] damaged = ReplaceLastStartXrefOffset(clean, "1");

        PdfReadDocument lenient = PdfReadDocument.Open(damaged, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });
        OfficeInvalidFileException strict = Assert.Throws<OfficeInvalidFileException>(() =>
            PdfReadDocument.Open(damaged, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }));

        PdfRepairDiagnostic repair = Assert.Single(lenient.RepairReport.Diagnostics, item => item.Code == "invalid-start-xref");
        Assert.Contains("rebuilt the object index", repair.Message, StringComparison.Ordinal);
        Assert.Contains("Cross-reference recovery", lenient.ExtractText(), StringComparison.Ordinal);
        Assert.Equal("invalid-start-xref", strict.Code);
    }

    [Fact]
    public void MissingStartXrefIsExplicitlyRebuiltOrRejectedByPolicy() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 3 >>\n%%EOF\n");

        PdfReadDocument lenient = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });
        OfficeInvalidFileException strict = Assert.Throws<OfficeInvalidFileException>(() =>
            PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }));

        Assert.Contains(lenient.RepairReport.Diagnostics, item => item.Code == "missing-start-xref");
        Assert.Equal("missing-start-xref", strict.Code);
    }

    [Fact]
    public void StartXrefIsFoundBehindTrailingBinaryBytesLongerThanOneSearchWindow() {
        byte[] clean = PdfDocument.Create().Paragraph(p => p.AddText("Trailing bytes")).ToBytes();
        var garbage = new byte[70_000];
        for (int i = 0; i < garbage.Length; i++) garbage[i] = (byte)(0x80 + i % 0x80);
        // Near misses, including a different case, must not be taken for the pointer.
        byte[] nearMisses = PdfEncoding.Latin1GetBytes(" startxre STARTXREF tartxref ");
        Buffer.BlockCopy(nearMisses, 0, garbage, garbage.Length - 65_540, nearMisses.Length);
        byte[] pdf = clean.Concat(garbage).ToArray();

        PdfReadDocument strict = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict });

        Assert.Empty(strict.RepairReport.Diagnostics);
        Assert.Contains("Trailing bytes", strict.ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void TrailerKeywordIgnoresCaseWhenStartXrefIsMissing() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "3 0 obj\n<< /Title (Upper-case trailer) >>\nendobj\n" +
            "TRAILER\n<< /Root 1 0 R /Info 3 0 R /Size 4 >>\n%%EOF\n\u00C4\u00D4\u00E9");

        PdfReadDocument lenient = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });

        Assert.Contains(lenient.RepairReport.Diagnostics, item => item.Code == "missing-start-xref");
        Assert.Equal("Upper-case trailer", lenient.Metadata.Title);
    }

    [Fact]
    public void IncorrectPageCountDoesNotHideReachablePagesAndStrictModeRejectsIt() {
        byte[] clean = PdfDocument.Create().Paragraph(p => p.AddText("Page one")).PageBreak().Paragraph(p => p.AddText("Page two")).ToBytes();
        string text = PdfEncoding.Latin1GetString(clean);
        Assert.Contains("/Count 2", text, StringComparison.Ordinal);
        byte[] damaged = PdfEncoding.Latin1GetBytes(text.Replace("/Count 2", "/Count 1"));

        PdfReadDocument lenient = PdfReadDocument.Open(damaged, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });
        OfficeInvalidFileException strict = Assert.Throws<OfficeInvalidFileException>(() => PdfReadDocument.Open(damaged, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict }));

        Assert.Equal(2, lenient.Pages.Count);
        PdfRepairDiagnostic diagnostic = Assert.Single(lenient.RepairReport.Diagnostics, item => item.Code == "incorrect-page-tree-count");
        Assert.True(diagnostic.WasRecovered);
        Assert.Equal("incorrect-page-tree-count", strict.Code);
    }

    [Fact]
    public void MissingPageKeepsItsPlaceWhenPagesAreReadExtractedAndMerged() {
        // The second page is a number instead of a page, and nothing in the file has the number of the third.
        const string page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << /Font << /F1 4 0 R >> >> /Contents ";
        byte[] damaged = BuildIndexedPdf("<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R 5 0 R 9 0 R 6 0 R] /Count 4 >>",
            page + "7 0 R >>", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "42", page + "8 0 R >>",
            "<< /Length 37 >>\nstream\nBT /F1 12 Tf 20 200 Td (Page 1) Tj ET\nendstream", "<< /Length 37 >>\nstream\nBT /F1 12 Tf 20 200 Td (Page 4) Tj ET\nendstream");

        using PdfDocument document = PdfDocument.Load(damaged);
        using PdfDocument extracted = document.Pages.Extract(4);
        using PdfDocument merged = PdfDocument.Merge(PdfDocument.Load(damaged), PdfDocument.Load(damaged));
        PdfReadDocument read = PdfReadDocument.Open(damaged);

        Assert.Equal(new[] { "Page 1", "", "", "Page 4" }, PageTexts(damaged));
        // A link to the missing page still leads to it.
        Assert.Equal(new[] { 3, 10, 9, 6 }, read.Pages.Select(static item => item.ObjectNumber));
        Assert.Equal(new[] { "Page 4" }, PageTexts(extracted.ToBytes()));
        Assert.Equal(new[] { "Page 1", "", "", "Page 4", "Page 1", "", "", "Page 4" }, PageTexts(merged.ToBytes()));
        Assert.Equal(new[] { "Page 2 ", "Page 3 " }, read.RepairReport.Diagnostics.Where(static item => item.Code == "invalid-page-tree-kid").Select(static item => item.Message.Substring(0, 7)));
        // Strict reading stops at the pages, whether the declared count gives them away or not.
        Assert.Equal("incorrect-page-tree-count", StrictCode(damaged));
        Assert.Equal("invalid-page-tree-kid", StrictCode(PdfEncoding.Latin1GetBytes(PdfEncoding.Latin1GetString(damaged).Replace("/Count 4", "/Count 2"))));

        static string? StrictCode(byte[] pdf) => Assert.Throws<OfficeInvalidFileException>(
            () => PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict })).Code;

        static string[] PageTexts(byte[] pdf) => PdfReadDocument.Open(pdf).Pages.Select(static page => page.ExtractText().Trim()).ToArray();
    }

    [Fact]
    public void ManyMissingPagesKeepTheirPlaces() {
        // Every other page is missing; without work per page that grows with the file this takes a moment.
        const int count = 40_000;
        string kids = string.Join(" ", Enumerable.Range(0, count).Select(static index => index % 2 == 0 ? "null" : (index / 2 + 3) + " 0 R"));
        byte[] damaged = BuildIndexedPdf(new[] { "<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /MediaBox [0 0 300 300] /Count " + count + " /Kids [" + kids + "] >>" }
            .Concat(Enumerable.Repeat("<< /Type /Page /Parent 2 0 R >>", count / 2)).ToArray());

        IReadOnlyList<PdfReadPage> pages = PdfReadDocument.Open(damaged).Pages;

        Assert.Equal(count, pages.Count);
        Assert.Equal(count, pages.Select(static page => page.ObjectNumber).Distinct().Count());
        Assert.All(Enumerable.Range(0, count), index => Assert.Equal(index % 2 == 0, pages[index].IsMissingFromSource));
    }

    [Fact]
    public void MalformedNameTreeBrokenDestinationAndOrphanAreDiagnosedWithoutDestructiveRepair() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Names << /Dests 7 0 R >> >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 300 300] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>\nendobj\n" +
            "4 0 obj\n<< /Length 0 >>\nstream\n\nendstream\nendobj\n" +
            "7 0 obj\n<< /Names [(bad) [99 0 R /Fit] (dangling)] >>\nendobj\n" +
            "8 0 obj\n<< /Type /Page /MediaBox [0 0 10 10] >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 9 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });

        Assert.Contains(document.RepairReport.Diagnostics, item => item.Code == "odd-name-tree-pairs" && !item.WasRecovered);
        Assert.Contains(document.RepairReport.Diagnostics, item => item.Code == "broken-named-destination" && !item.WasRecovered);
        Assert.Contains(document.RepairReport.Diagnostics, item => item.Code == "orphaned-semantic-objects" && item.ObjectNumber == 8 && !item.WasRecovered);
        Assert.True(document.RepairReport.DetectionOnlyCount >= 3);
    }

    [Fact]
    public void RepeatedReferencesRemainReachableWhileUnreferencedSemanticObjectsAreReported() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Extra [5 0 R 5 0 R 5 0 R] >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "5 0 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "8 0 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 9 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        PdfRepairDiagnostic orphan = Assert.Single(
            document.RepairReport.Diagnostics,
            item => item.Code == "orphaned-semantic-objects");
        Assert.Equal(8, orphan.ObjectNumber);
    }

    [Fact]
    public void CyclicReferencesRemainBoundedWhileUnreferencedSemanticObjectsAreReported() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Extra 5 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "5 0 obj\n<< /Back 1 0 R >>\nendobj\n" +
            "8 0 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 9 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        PdfRepairDiagnostic orphan = Assert.Single(
            document.RepairReport.Diagnostics,
            item => item.Code == "orphaned-semantic-objects");
        Assert.Equal(8, orphan.ObjectNumber);
    }

    [Fact]
    public void OrphanSummaryReportsLowestObjectNumberRegardlessOfDefinitionOrder() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Extra [5 0 R 5 0 R] >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "9 0 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "5 0 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "4 0 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 10 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        PdfRepairDiagnostic orphan = Assert.Single(
            document.RepairReport.Diagnostics,
            item => item.Code == "orphaned-semantic-objects");
        Assert.Equal(4, orphan.ObjectNumber);
        Assert.Contains("2 unreachable semantic object(s)", orphan.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void GenerationMismatchDoesNotHideAnOrphanedSemanticObject() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Extra 5 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "5 1 obj\n<< /Type /Annot /Subtype /Text >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 6 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        PdfRepairDiagnostic orphan = Assert.Single(
            document.RepairReport.Diagnostics,
            item => item.Code == "orphaned-semantic-objects");
        Assert.Equal(5, orphan.ObjectNumber);
    }

    [Fact]
    public void InvalidNameTreeGenerationDoesNotSkipAValidSibling() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Names << /Dests 7 0 R >> >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] >>\nendobj\n" +
            "7 0 obj\n<< /Kids [8 0 R 8 1 R] >>\nendobj\n" +
            "8 1 obj\n<< /Names [(bad) [99 0 R /Fit] (dangling)] >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 9 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        Assert.Contains(document.RepairReport.Diagnostics, item => item.Code == "invalid-name-tree-node");
        Assert.Contains(document.RepairReport.Diagnostics, item => item.Code == "odd-name-tree-pairs");
        Assert.Contains(document.RepairReport.Diagnostics, item => item.Code == "broken-named-destination");
    }

    [Fact]
    public void DuplicateObjectIdentifierWithoutIncrementalChainUsesLastDefinitionAndReportsRecovery() {
        byte[] pdf = PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "7 0 obj\n(first)\nendobj\n" +
            "7 0 obj\n(second)\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 8 >>\n%%EOF\n");

        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Lenient });

        PdfRepairDiagnostic duplicate = Assert.Single(document.RepairReport.Diagnostics, item => item.Code == "duplicate-object-identifier");
        Assert.Equal(7, duplicate.ObjectNumber);
        Assert.True(duplicate.WasRecovered);
    }

    /// <summary>Writes the objects numbered from 1 with a matching cross-reference table.</summary>
    private static byte[] BuildIndexedPdf(params string[] objects) {
        var pdf = new System.Text.StringBuilder("%PDF-1.7\n");
        var table = new System.Text.StringBuilder("0000000000 65535 f \n");
        for (int index = 0; index < objects.Length; index++) {
            table.Append(pdf.Length.ToString("D10", System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n \n");
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int start = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Length + 1).Append('\n').Append(table).Append("trailer\n<< /Size ").Append(objects.Length + 1)
            .Append(" /Root 1 0 R >>\nstartxref\n").Append(start).Append("\n%%EOF");
        return PdfEncoding.Latin1GetBytes(pdf.ToString());
    }

    private static byte[] BuildStreamPdf(
        string lengthEntry,
        string streamData = "BT (Recovered stream text) Tj ET",
        string extraObjects = "") {
        string dictionary = string.IsNullOrEmpty(lengthEntry) ? "<< >>" : "<< " + lengthEntry + " >>";
        string additionalObjects = string.IsNullOrEmpty(extraObjects)
            ? string.Empty
            : extraObjects.TrimEnd('\r', '\n') + "\n";
        return PdfEncoding.Latin1GetBytes(
            "%PDF-1.7\n" +
            "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Contents 4 0 R >>\nendobj\n" +
            "4 0 obj\n" + dictionary + "\nstream\n" + streamData + "\nendstream\nendobj\n" +
            additionalObjects +
            "trailer\n<< /Root 1 0 R /Size 5 >>\nstartxref\n0\n%%EOF\n");
    }

    private static byte[] ReplaceLastStartXrefOffset(byte[] pdf, string replacement) {
        string text = PdfEncoding.Latin1GetString(pdf);
        int marker = text.LastIndexOf("startxref", StringComparison.Ordinal);
        Assert.True(marker >= 0);
        int start = marker + "startxref".Length;
        while (start < text.Length && char.IsWhiteSpace(text[start])) start++;
        int end = start;
        while (end < text.Length && char.IsDigit(text[end])) end++;
        return PdfEncoding.Latin1GetBytes(text.Substring(0, start) + replacement + text.Substring(end));
    }
}
