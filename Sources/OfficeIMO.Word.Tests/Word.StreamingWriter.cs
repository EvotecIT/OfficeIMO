using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
#if NET5_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Tests;

public partial class Word {
    private static readonly byte[] StreamingBadge = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAYAAADED76LAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAAXSURBVChTY2Bg6P6PjG8tVUDBDCNDAQBN1YUB/28wGQAAAABJRU5ErkJggg==");

    [Fact]
    public void StreamingWriterProducesAValidMixedDocumentOnAForwardOnlyStream() {
        using var buffer = new MemoryStream();
        using var forward = new ForwardOnlyWordStream(buffer);
        using (var writer = WordDocument.CreateWriter(forward, leaveOpen: true)) WriteStreamingFixture(writer);
        Assert.True(forward.CanWrite);
        buffer.Position = 0;
        using var package = WordprocessingDocument.Open(buffer, false);
        var validation = new OpenXmlValidator().Validate(package).ToArray();
        Assert.True(validation.Length == 0, string.Join(Environment.NewLine, validation.Select(item => item.Path?.XPath + ": " + item.Description)));

        var main = package.MainDocumentPart!;
        var body = main.Document.Body!;
        Assert.Contains(body.Descendants<W.Paragraph>(), paragraph =>
            paragraph.InnerText == "Inventory – 林" && paragraph.ParagraphProperties?.ParagraphStyleId?.Val?.Value == "Workshop");
        Assert.Contains(body.Descendants<W.Run>(), run => run.InnerText == " counted" &&
            run.RunProperties?.RunStyle?.Val?.Value == "EmphasisFixture");
        Assert.Single(body.Descendants<W.TabChar>());
        Assert.Single(body.Descendants<W.Break>());
        var tables = body.Elements<W.Table>().ToArray();
        Assert.Equal(2, tables.Length);
        Assert.Equal(new[] { "Species", "Count", "Maple", "8" }, tables[0].Descendants<W.TableCell>().Select(cell => cell.InnerText));
        Assert.Equal("Birch12", tables[1].InnerText);
        var separator = Assert.IsType<W.Paragraph>(tables[0].NextSibling());
        Assert.Empty(separator.InnerText);
        Assert.Same(tables[1], separator.NextSibling());
        var complex = Assert.Single(body.Descendants<W.Run>(), run => run.InnerText == "\u05e2\u05d1\u05e8\u05d9\u05ea");
        Assert.Contains(complex.RunProperties!.ChildElements, item => item.LocalName == "bCs");
        var emphasis = Assert.Single(main.StyleDefinitionsPart!.Styles!.Elements<W.Style>(),
            style => style.StyleId?.Value == "EmphasisFixture");
        Assert.Contains(emphasis.StyleRunProperties!.ChildElements, item => item.LocalName == "iCs");
        Assert.Equal(2, body.Descendants<W.Drawing>().Count());
        using Stream image = Assert.Single(main.ImageParts).GetStream();
        using var payload = new MemoryStream();
        image.CopyTo(payload);
        Assert.Equal(StreamingBadge, payload.ToArray());
        var sections = body.Descendants<W.SectionProperties>().ToArray();
        Assert.Equal(2, sections.Length);
        Assert.Equal(W.PageOrientationValues.Landscape, sections[1].GetFirstChild<W.PageSize>()!.Orient!.Value);
        Assert.Equal(new[] { "Inventory header", "Review header" }, main.HeaderParts.Select(part => part.Header.InnerText).OrderBy(text => text));
        Assert.Equal(new[] { "Inventory footer", "Review footer" }, main.FooterParts.Select(part => part.Footer.InnerText).OrderBy(text => text));
        var numbered = Assert.Single(body.Descendants<W.NumberingProperties>());
        Assert.Equal(1, numbered.NumberingId!.Val!.Value);
        Assert.Equal(4, Assert.Single(main.NumberingDefinitionsPart!.Numbering!.Descendants<W.StartNumberingValue>()).Val!.Value);
    }

    [Fact]
    public void StreamingWriterKeepsTheDestinationWhenCancelledOrCompetingWithAnotherWriter() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-Word-Stream-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string cancelled = Path.Combine(directory, "cancelled.docx");
        string contested = Path.Combine(directory, "contested.docx");
        try {
            using (var writer = WordDocument.CreateWriter(cancelled)) {
                writer.WriteParagraph("Unpublished");
                Assert.Throws<OperationCanceledException>(() => writer.Complete(cancellationToken: new CancellationToken(true)));
            }
            Assert.False(File.Exists(cancelled));
            Assert.Empty(Directory.GetFiles(directory));

            using (var writer = WordDocument.CreateWriter(contested, new WordWriterOptions { NoClobber = true })) {
                writer.WriteParagraph("Unpublished");
                File.WriteAllText(contested, "Another creator's file");
                Assert.ThrowsAny<IOException>(() => writer.Complete());
            }
            Assert.Equal("Another creator's file", File.ReadAllText(contested));
            Assert.Equal(contested, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void StreamingWriterInvalidLaterTableRowPoisonsStagedOutput() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-Word-Stream-" + Guid.NewGuid().ToString("N") + ".docx");
        try {
            using (var writer = WordDocument.CreateWriter(path)) {
                var rows = new IReadOnlyList<string>[] { new[] { "One", "Two" }, new[] { "Incomplete" } };
                Assert.Throws<ArgumentException>(() => writer.WriteTable(rows));
                Assert.Throws<InvalidOperationException>(() => writer.Complete());
            }
            Assert.False(File.Exists(path));
        } finally {
            File.Delete(path);
        }
    }

#if NET5_0_OR_GREATER
    [SupportedOSPlatform("windows")]
#endif
    [WordDesktopLayoutFact]
    [Trait("Category", "MicrosoftOfficeInteroperability")]
    public void StreamingWriterOpensInDesktopWordWithoutRepair() {
        Assert.True(IsWindowsPlatform(), "Desktop Word qualification requires Windows.");
        foreach (Process running in Process.GetProcessesByName("WINWORD")) {
            using (running) Assert.Fail("Close Word before running the standalone qualification.");
        }
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-Word-Stream-" + Guid.NewGuid().ToString("N") + ".docx");
        try {
            using (var writer = WordDocument.CreateWriter(path)) WriteStreamingFixture(writer);
            var failure = new List<string>();
            var worker = new Thread(() => {
                object? word = null;
                object? documents = null;
                object? document = null;
                try {
                    word = CreateWordComApplication();
                    documents = GetComProperty(word, "Documents");
                    // Supply OpenAndRepair=false explicitly. Ordinary alerts stay enabled.
                    SetComProperty(word, "DisplayAlerts", -1);
                    object missing = Missing.Value;
                    document = InvokeCom(documents!, "Open", path, false, true, false,
                        missing, missing, false, missing, missing, missing, missing, false, false);
                    dynamic opened = document!;
                    Assert.Equal(2, (int)opened.Sections.Count);
                    Assert.Equal("Inventory – 林", ((string)opened.Paragraphs.Item(1).Range.Text).TrimEnd('\r'));
                    Assert.Contains("counted", (string)opened.Content.Text);
                    Assert.Equal(2, (int)opened.Tables.Count);
                    Assert.Equal("Maple", ((string)opened.Tables.Item(1).Cell(2, 1).Range.Text).TrimEnd('\r', '\a'));
                    Assert.Equal("Birch", ((string)opened.Tables.Item(2).Cell(1, 1).Range.Text).TrimEnd('\r', '\a'));
                    dynamic emphasis = opened.Content.Duplicate;
                    Assert.True((bool)emphasis.Find.Execute("\u05e2\u05d1\u05e8\u05d9\u05ea"));
                    Assert.Equal(-1, (int)emphasis.Font.BoldBi);
                    Assert.Equal(-1, (int)emphasis.Font.ItalicBi);
                    Assert.Equal(2, (int)opened.InlineShapes.Count);
                    Assert.Equal("4.", (string)opened.Paragraphs.Item(3).Range.ListFormat.ListString);
                    Assert.Equal("Inventory header", ((string)opened.Sections.Item(1).Headers.Item(1).Range.Text).TrimEnd('\r'));
                    Assert.Equal("Review footer", ((string)opened.Sections.Item(2).Footers.Item(1).Range.Text).TrimEnd('\r'));
                } catch (Exception exception) {
                    failure.Add(DescribeWordComFailure(exception));
                } finally {
                    // An exception that leaves this thread would end the test host, so cleanup failures are recorded.
                    try {
                        try {
                            CloseWordComDocument(document);
                        } finally {
                            QuitWordComApplication(word);
                        }
                    } catch (Exception exception) {
                        failure.Add(DescribeWordComFailure(exception));
                    } finally {
                        ReleaseComObject(document);
                        ReleaseComObject(documents);
                        ReleaseComObject(word);
                    }
                }
            }) { IsBackground = true };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
            Assert.True(worker.Join(WordComOpenTimeout), "Word did not open the fixture within the COM timeout.");
            Assert.True(failure.Count == 0, string.Join(Environment.NewLine, failure));
        } finally {
            File.Delete(path);
        }
    }

    private static void WriteStreamingFixture(WordDocumentWriter writer) {
        writer.DefineParagraphStyle("Workshop", "Workshop", new WordWriterRunOptions { Bold = true, FontSize = OfficeLength.Points(16) });
        writer.DefineCharacterStyle("EmphasisFixture", "Fixture emphasis", new WordWriterRunOptions { Italic = true });
        int list = writer.DefineList(numbered: true, start: 4);
        writer.DefineImage("badge", OfficeImageFormat.Png, () => new MemoryStream(StreamingBadge, writable: false));
        writer.WriteParagraph("Inventory – 林", new WordWriterParagraphOptions { StyleId = "Workshop" });
        writer.WriteFormattedParagraph(new[] {
            new WordWriterRun("Birch\t and maple\n"),
            new WordWriterRun(" counted", new WordWriterRunOptions { StyleId = "EmphasisFixture", Underline = true })
        });
        writer.WriteParagraph("Check the count", new WordWriterParagraphOptions { ListId = list });
        writer.WriteTable(new IReadOnlyList<string>[] { new[] { "Species", "Count" }, new[] { "Maple", "8" } });
        writer.WriteTable(new IReadOnlyList<string>[] { new[] { "Birch", "12" } });
        writer.WriteFormattedParagraph(new[] {
            new WordWriterRun("\u05e2\u05d1\u05e8\u05d9\u05ea",
                new WordWriterRunOptions { StyleId = "EmphasisFixture", Bold = true })
        });
        writer.WriteImage("badge", OfficeLength.Points(20), OfficeLength.Points(20), "Inventory badge");
        writer.WriteSectionBreak(new WordWriterSectionOptions { Header = "Inventory header", Footer = "Inventory footer" });
        writer.WriteParagraph("Review by station");
        writer.WriteImage("badge", OfficeLength.Points(20), OfficeLength.Points(20));
        writer.Complete(new WordWriterSectionOptions {
            Orientation = OfficePageOrientation.Landscape,
            Header = "Review header",
            Footer = "Review footer"
        });
    }

    private sealed class ForwardOnlyWordStream(Stream inner) : Stream {
        private bool _disposed;
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => !_disposed;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => inner.Write(buffer, offset, count);
        protected override void Dispose(bool disposing) {
            if (disposing) _disposed = true;
            base.Dispose(disposing);
        }
    }
}
