using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Markup that older or careless programs write in an unusual way keeps the text it holds.</summary>
public sealed class ReaderUnusualMarkupTests {
    private static readonly OfficeDocumentReader All = ReaderTestReaders.All;

    [Theory]
    // A star in the middle of a group marks no data of its own, and neither does one before a character style.
    [InlineData("{\\rtf1\\ansi First {\\i\\f0\\*\\cs7 second} third}", "First second third")]
    [InlineData("{\\rtf1\\ansi First {\\*\\cs15\\b second} third{\\*\\generator Some program;}}", "First second third")]
    // The text shown for an embedded object, when the object itself is not read.
    [InlineData("{\\rtf1\\ansi First {\\object\\objemb{\\*\\objdata 0105}{\\result second}} third}", "First second third")]
    public void RtfTextBesideMarkedGroupsIsRead(string rtf, string expected) =>
        Assert.Equal(expected, All.ReadDocument(Encoding.ASCII.GetBytes(rtf), "letter.rtf").GetText());

    [Fact]
    public void MixedXmlContentKeepsItsOrder() {
        string text = All.ReadDocument(Encoding.UTF8.GetBytes("<p>H<sub>2</sub>O is <!-- note -->cold<br/> today</p>"), "note.xml").GetText();
        Assert.Equal(new[] { "p[1] | element | H", "p[1]/sub[1] | element | 2", "p[1]/text()[2] | text | O is cold", "p[1]/br[1] | element | ", "p[1]/text()[3] | text | today" },
            text.Replace("\r\n", "\n").Split('\n').Skip(1));
    }

    [Fact]
    public void SubtitleTextAfterABlankLineBelongsToItsCue() {
        string source = "1\n00:00:01,000 --> 00:00:02,000\nFirst\n\nsecond\nthird\n\n2\n00:00:03,000 --> 00:00:04,000\n\nAfter a gap\n\n3\n00:00:05,000 --> 00:00:06,000\nLast\n";
        OfficeDocumentReadResult result = All.ReadDocument(Encoding.UTF8.GetBytes(source), "film.srt");
        Assert.Equal(new[] { "First\n\nsecond\nthird", "After a gap", "Last" },
            result.Chunks.Select(static chunk => chunk.Text.Replace("\r\n", "\n")));
    }

    [Fact]
    public void AWorkbookWithLowerCasePartNamesAndBackslashesIsRead() {
        using var package = new MemoryStream();
        using (ExcelDocument workbook = ExcelDocument.Create()) {
            workbook.AddSheet("Data").Cell(1, 1).Value("Kept words");
            workbook.Save(package);
        }
        using var lower = new MemoryStream();
        using (var source = new ZipArchive(package, ZipArchiveMode.Read))
        using (var target = new ZipArchive(lower, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in source.Entries) {
                using Stream from = entry.Open(), to = target.CreateEntry(entry.FullName.ToLowerInvariant().Replace('/', '\\')).Open();
                from.CopyTo(to);
            }
        }
        Assert.Contains("Kept words", All.ReadDocument(lower.ToArray(), "rows.xlsx").GetText());
    }
}
