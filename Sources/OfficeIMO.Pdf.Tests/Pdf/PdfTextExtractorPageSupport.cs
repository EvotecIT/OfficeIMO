using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfTextExtractorPageTests {
    private static byte[] BuildThreePagePdf() {
        var doc = PdfDocument.Create();
        doc.Compose(compose => {
            compose.Page(page => {
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("First page marker"))));
            });

            compose.Page(page => {
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Second page marker"))));
            });

            compose.Page(page => {
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Third page marker"))));
            });
        });

        return doc.ToBytes();
    }

    private static byte[] BuildTwoColumnPdf() {
        return PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(260)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Compose(document =>
                document.Page(page =>
                    page.Content(content =>
                        content.Row(row => row
                            .Gap(global::OfficeIMO.OfficeLength.Points(36))
                            .PercentColumn(50, column => column
                                .Paragraph(p => p.AddText("Left Start marker"))
                                .Paragraph(p => p.AddText("Left Finish marker")))
                            .PercentColumn(50, column => column
                                .Paragraph(p => p.AddText("Right Start marker"))
                                .Paragraph(p => p.AddText("Right Finish marker")))))))
            .ToBytes();
    }

    private static byte[] BuildMarkdownPdf() {
        return PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .H1("Markdown Heading")
            .Paragraph(p => p.AddText("Markdown readback marker."))
            .Table(new[] {
                new[] { "Code", "Name", "Qty" },
                new[] { "A-100", "Alpha", "2" },
                new[] { "B-200", "Beta", "14" }
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(170), global::OfficeIMO.OfficeLength.Points(60) },
                HeaderRowCount = 1,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .ToBytes();
    }

    private static byte[] BuildThreePageMarkdownPdf() {
        return PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(220)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .H1("First Page")
            .Paragraph(p => p.AddText("First markdown marker."))
            .PageBreak()
            .H1("Second Page")
            .Paragraph(p => p.AddText("Second markdown marker."))
            .PageBreak()
            .H1("Third Page")
            .Paragraph(p => p.AddText("Third markdown marker."))
            .ToBytes();
    }

    private static MemoryStream BuildPrefixedStream(byte[] pdf) {
        var data = new byte[pdf.Length + 5];
        data[0] = 1;
        data[1] = 2;
        data[2] = 3;
        data[3] = 4;
        data[4] = 5;
        Array.Copy(pdf, 0, data, 5, pdf.Length);
        return new MemoryStream(data);
    }

    private static MemoryStream CreateOutputStream(out int prefixLength) {
        byte[] prefix = Encoding.ASCII.GetBytes("output-prefix");
        var stream = new MemoryStream();
        stream.Write(prefix, 0, prefix.Length);
        prefixLength = prefix.Length;
        return stream;
    }

    private static string GetOutputText(MemoryStream output, int prefixLength) {
        byte[] bytes = output.ToArray();
        Assert.True(bytes.Length > prefixLength);
        Assert.Equal(0, output.Position);
        return Encoding.UTF8.GetString(bytes);
    }

    private static string Normalize(string text) {
        return text.Replace(" ", string.Empty);
    }

    private static void AssertColumnAwareTextOrder(string text) {
        string normalized = Normalize(text);
        int leftStart = normalized.IndexOf("LeftStart", StringComparison.Ordinal);
        int leftFinish = normalized.IndexOf("LeftFinish", StringComparison.Ordinal);
        int rightStart = normalized.IndexOf("RightStart", StringComparison.Ordinal);
        int rightFinish = normalized.IndexOf("RightFinish", StringComparison.Ordinal);

        Assert.True(leftStart >= 0, "Expected left column start marker to be extracted.");
        Assert.True(leftFinish > leftStart, "Expected left column markers to preserve top-to-bottom order.");
        Assert.True(rightStart >= 0, "Expected right column start marker to be extracted.");
        Assert.True(rightFinish > rightStart, "Expected right column markers to preserve top-to-bottom order.");
        Assert.True(leftFinish < rightStart,
            $"Expected column-aware extraction to finish the left column before reading the right column. Text: {text}");
    }

    private static void AssertContainsInOrder(string text, params string[] markers) {
        int lastIndex = -1;
        for (int i = 0; i < markers.Length; i++) {
            int index = text.IndexOf(markers[i], lastIndex + 1, StringComparison.Ordinal);
            Assert.True(index > lastIndex, $"Expected marker '{markers[i]}' after index {lastIndex}. Text: {text}");
            lastIndex = index;
        }
    }

    private static int CountOccurrences(string text, string marker) {
        int count = 0;
        int index = 0;
        while (true) {
            index = text.IndexOf(marker, index, StringComparison.Ordinal);
            if (index < 0) {
                return count;
            }

            count++;
            index += marker.Length;
        }
    }

    private sealed class WriteOnlyStream : Stream {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => 0;

        public override long Position {
            get => 0;
            set => throw new NotSupportedException();
        }

        public override void Flush() {
        }

        public override int Read(byte[] buffer, int offset, int count) {
            throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin origin) {
            throw new NotSupportedException();
        }

        public override void SetLength(long value) {
            throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) {
        }
    }

    private sealed class ReadOnlyStream : MemoryStream {
        public override bool CanWrite => false;
    }
}
