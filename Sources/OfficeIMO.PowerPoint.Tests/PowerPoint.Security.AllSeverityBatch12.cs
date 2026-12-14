using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointAllSeverityBatch12SecurityTests {
    [Fact]
    public async Task LoadApisEnforceInputBudgetForSeekableAndNonSeekableStreams() {
        byte[] package;
        using (PowerPointDocument source =
               PowerPointDocument.Create()) {
            source.AddSlide().AddTextBox("safe");
            package = source.ToBytes();
        }
        var restrictive = new PowerPointLoadOptions {
            MaxInputBytes = package.Length - 1L
        };

        using var seekable = new MemoryStream(package, writable: false);
        Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
            PowerPointDocument.Load(seekable, restrictive)).LimitName);

        using var nonSeekable = new Batch12NonSeekableStream(package);
        Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
            PowerPointDocument.Load(nonSeekable, restrictive)).LimitName);

        using var asyncStream = new Batch12NonSeekableStream(package);
        Assert.Equal("MaxInputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() =>
            PowerPointDocument.LoadAsync(asyncStream, restrictive))).LimitName);

        using var validStream = new MemoryStream(package, writable: false);
        using PowerPointDocument valid = PowerPointDocument.Load(
            validStream,
            new PowerPointLoadOptions { MaxInputBytes = package.Length });
        Assert.Single(valid.Slides);
    }

    [Fact]
    public void DuplicateSlideRejectsCyclicPartRelationships() {
        using var input = new MemoryStream();
        using (PowerPointDocument source = PowerPointDocument.Create()) {
            source.AddSlide();
            source.Save(input);
        }
        input.Position = 0;
        using (var fixture = PresentationDocument.Open(input, isEditable: true)) {
            SlidePart slide = Assert.Single(fixture.PresentationPart!.SlideParts);
            ExtendedPart first = slide.AddExtendedPart("urn:officeimo:test:first", "application/xml", "rIdCycleFirst");
            ExtendedPart second = first.AddExtendedPart("urn:officeimo:test:second", "application/xml", "rIdCycleSecond");
            WritePart(first, "<first />");
            WritePart(second, "<second />");
            second.AddPart(first, "rIdCycleBack");
        }
        input.Position = 0;
        using var presentation = PowerPointDocument.Load(input);
        int originalPartCount = presentation.EditablePackage!.PartNames.Count();

        InvalidDataException exception = Assert.Throws<InvalidDataException>(
            () => presentation.DuplicateSlide(0));

        Assert.Contains("cycle", exception.Message, StringComparison.Ordinal);
        Assert.Single(presentation.Slides);
        Assert.Equal(originalPartCount, presentation.EditablePackage.PartNames.Count());
    }

    [Fact]
    public void ConversionPreservesConfiguredInputBudget() {
        string root = Path.Combine(Path.GetTempPath(),
            "officeimo-powerpoint-conversion-" + Guid.NewGuid().ToString("N"));
        string sourcePath = Path.Combine(root, "source.pptx");
        string destinationPath = Path.Combine(root, "destination.pptx");
        Directory.CreateDirectory(root);
        try {
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create(sourcePath)) {
                presentation.AddSlide().AddTextBox("safe");
                presentation.Save();
            }
            long sourceLength = new FileInfo(sourcePath).Length;
            var options = new PowerPointDocumentConversionOptions {
                LoadOptions = new PowerPointLoadOptions {
                    MaxInputBytes = sourceLength - 1L
                }
            };

            Assert.Equal("MaxInputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
                PowerPointDocument.AnalyzeConversion(
                    sourcePath, destinationPath, options)).LimitName);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, true);
        }
    }

    private static void WritePart(OpenXmlPart part, string content) {
        using Stream stream = part.GetStream(FileMode.Create,
            FileAccess.Write);
        using var writer = new StreamWriter(stream);
        writer.Write(content);
    }

    private sealed class Batch12NonSeekableStream : Stream {
        private readonly MemoryStream _inner;

        internal Batch12NonSeekableStream(byte[] bytes) {
            _inner = new MemoryStream(bytes, writable: false);
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) =>
            _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) =>
            throw new NotSupportedException();
        public override void SetLength(long value) =>
            throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) =>
            throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
