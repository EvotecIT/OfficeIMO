using OfficeIMO.Reader;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("ReaderRegistryNonParallel")]
public sealed class ReaderContentLineTests {
    [Fact]
    public void CalendarAndVCardKindsAndCapabilitiesAreBuiltIn() {
        Assert.Equal(21, (int)ReaderInputKind.Calendar);
        Assert.Equal(22, (int)ReaderInputKind.VCard);
        Assert.Equal(ReaderInputKind.Calendar, OfficeIMO.Reader.Tests.ReaderTestReaders.All.DetectKind("meeting.ics"));
        Assert.Equal(ReaderInputKind.Calendar, OfficeIMO.Reader.Tests.ReaderTestReaders.All.DetectKind("meeting.vcs"));
        Assert.Equal(ReaderInputKind.VCard, OfficeIMO.Reader.Tests.ReaderTestReaders.All.DetectKind("contact.vcf"));
        Assert.Equal(ReaderInputKind.VCard, OfficeIMO.Reader.Tests.ReaderTestReaders.All.DetectKind("contact.vcard"));

        ReaderHandlerCapability calendar = Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities,
            capability => capability.Id == "officeimo.reader.calendar");
        ReaderHandlerCapability vcard = Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities,
            capability => capability.Id == "officeimo.reader.vcard");
        Assert.Equal(ReaderInputKind.Calendar, calendar.Kind);
        Assert.Equal(ReaderInputKind.VCard, vcard.Kind);
        Assert.Contains(".ics", calendar.Extensions);
        Assert.Contains(".vcs", calendar.Extensions);
        Assert.Contains(".vcf", vcard.Extensions);
        Assert.Contains(".vcard", vcard.Extensions);
    }

    [Fact]
    public void CalendarReadUsesNativeParserAndRetainsUnknownProperties() {
        byte[] bytes = Encoding.UTF8.GetBytes("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Reader//EN\r\n" +
            "BEGIN:VEVENT\r\nUID:reader-event\r\nSUMMARY:Reader meeting\r\nX-READER-UNKNOWN:kept\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        ReaderDetectionResult detection = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(bytes, "renamed.bin");
        ReaderChunk[] chunks = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(bytes, "meeting.ics").ToArray();
        OfficeDocumentReadResult result = OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(bytes, "meeting.ics");

        Assert.Equal(ReaderInputKind.Calendar, detection.Kind);
        Assert.Equal(ReaderInputKind.Calendar, result.Kind);
        Assert.NotEmpty(chunks);
        Assert.All(chunks, chunk => Assert.Equal(ReaderInputKind.Calendar, chunk.Kind));
        Assert.Contains(chunks, chunk => chunk.Text.Contains("SUMMARY:Reader meeting") &&
            chunk.Text.Contains("X-READER-UNKNOWN:kept"));
    }

    [Fact]
    public async Task ReadsKeepTheValidEventsAndReportTheLinesTheyLeaveOut() {
        byte[] bytes = Encoding.UTF8.GetBytes("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Reader//EN\r\nBEGIN:VEVENT\r\nSUMMARY:Kept meeting\r\n" +
            "a line without a delimiter\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");
        OfficeDocumentReader reader = OfficeIMO.Reader.Tests.ReaderTestReaders.All;

        foreach (OfficeDocumentReadResult result in new[] { reader.ReadDocument(bytes, "meeting.ics"), await reader.ReadDocumentAsync(bytes, "meeting.ics") }) {
            Assert.Contains("SUMMARY:Kept meeting", result.GetText());
            Assert.Contains("Line 6 ", Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_CONTENT_LINE_SKIPPED").Message);
        }
    }

    [Fact]
    public void VCardReadSupportsMultipleCardsAndContentDetection() {
        byte[] bytes = Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:First contact\r\nEND:VCARD\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Second contact\r\nEND:VCARD\r\n");

        ReaderDetectionResult detection = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(bytes, "renamed.bin");
        ReaderChunk[] chunks = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(bytes, "contacts.vcf").ToArray();

        Assert.Equal(ReaderInputKind.VCard, detection.Kind);
        Assert.NotEmpty(chunks);
        Assert.All(chunks, chunk => Assert.Equal(ReaderInputKind.VCard, chunk.Kind));
        Assert.Contains(chunks, chunk => chunk.Text.Contains("FN:First contact") &&
            chunk.Text.Contains("FN:Second contact"));
    }

    [Fact]
    public void VCardReadRoundTripsLegacyEscapedQuoteParameters() {
        byte[] bytes = Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN;X-NAME=\"Doe\\\", John\":Legacy contact\r\nEND:VCARD\r\n");

        ReaderChunk[] chunks = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(bytes, "legacy.vcf").ToArray();

        Assert.NotEmpty(chunks);
        Assert.Contains(chunks, chunk =>
            chunk.Text.Contains("X-NAME=\"Doe\\\", John\"", StringComparison.Ordinal) &&
            chunk.Text.Contains("Legacy contact", StringComparison.Ordinal));
    }

    [Fact]
    public void CalendarVCardAndUnknownChunksUseDistinctStableIdNamespaces() {
        byte[] calendarBytes = Encoding.UTF8.GetBytes("BEGIN:VCALENDAR\r\nVERSION:2.0\r\n" +
            "PRODID:-//Reader//EN\r\nEND:VCALENDAR\r\n");
        byte[] vcardBytes = Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:4.0\r\n" +
            "FN:Reader contact\r\nEND:VCARD\r\n");
        byte[] unknownBytes = { 0, 1, 2, 3, 4, 5, 6, 7 };

        ReaderChunk calendar = Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(
            calendarBytes, "shared.bin"));
        ReaderChunk vcard = Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(
            vcardBytes, "shared.bin"));
        ReaderChunk unknown = Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(
            unknownBytes, "shared.bin"));

        Assert.Equal(ReaderInputKind.Calendar, calendar.Kind);
        Assert.Equal(ReaderInputKind.VCard, vcard.Kind);
        Assert.Equal(ReaderInputKind.Unknown, unknown.Kind);
        Assert.StartsWith("calendar:", calendar.Id, StringComparison.Ordinal);
        Assert.StartsWith("vcard:", vcard.Id, StringComparison.Ordinal);
        Assert.StartsWith("unknown:", unknown.Id, StringComparison.Ordinal);
        Assert.Equal(3, new[] { calendar.Id, vcard.Id, unknown.Id }.Distinct().Count());
        Assert.Equal(calendar.Id, Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(
            calendarBytes, "shared.bin")).Id);
        Assert.Equal(vcard.Id, Assert.Single(OfficeIMO.Reader.Tests.ReaderTestReaders.All.Enumerate(
            vcardBytes, "shared.bin")).Id);
    }

    [Theory]
    [InlineData("BEGIN:VCALENDARJUNK\r\nplain text\r\n", ReaderInputKind.Calendar)]
    [InlineData("BEGIN:VCARDINAL\r\nplain text\r\n", ReaderInputKind.VCard)]
    public void ContentDetectionRequiresAnExactContentLineRoot(
        string content, ReaderInputKind falsePositiveKind) {
        ReaderDetectionResult detection = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(
            Encoding.UTF8.GetBytes(content), "renamed.bin");

        Assert.NotEqual(falsePositiveKind, detection.Kind);
    }

    [Theory]
    [InlineData(" BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR\r\n", ReaderInputKind.Calendar)]
    [InlineData("\tBEGIN:VCARD\r\nVERSION:4.0\r\nEND:VCARD\r\n", ReaderInputKind.VCard)]
    [InlineData("\r\n BEGIN:VCARD\r\nVERSION:4.0\r\nEND:VCARD\r\n", ReaderInputKind.VCard)]
    [InlineData("\r\n\uFEFFBEGIN:VCARD\r\nVERSION:4.0\r\nEND:VCARD\r\n", ReaderInputKind.VCard)]
    public void ContentDetectionRejectsIndentedContentLineRoots(
        string content, ReaderInputKind falsePositiveKind) {
        ReaderDetectionResult detection = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(
            Encoding.UTF8.GetBytes(content), "renamed.bin");

        Assert.NotEqual(falsePositiveKind, detection.Kind);
    }

    [Fact]
    public void ContentDetectionAllowsEmptyPhysicalLinesBeforeAContentLineRoot() {
        ReaderDetectionResult detection = OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(
            Encoding.ASCII.GetBytes("\r\n\nBEGIN:VCARD\r\nVERSION:4.0\r\nEND:VCARD\r\n"),
            "renamed.bin");

        Assert.Equal(ReaderInputKind.VCard, detection.Kind);
    }
}
