using OfficeIMO.Reader;
using OfficeIMO.Reader.Rtf;
using OfficeIMO.Rtf;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("ReaderRegistryNonParallel")]
public sealed class ReaderRtfModularTests {
    [Fact]
    public void DocumentReaderRtf_ReportsMissingStylesInChunksAndRichDocuments() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Unknown style").StyleId = 9;
        var result = RtfReaderAdapter.Read(document);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "RtfStyleReferenceMissing");
        Assert.Contains(result.Value[0].Warnings!, item => item.StartsWith("RtfStyleReferenceMissing:", StringComparison.Ordinal));
        Assert.Throws<RtfConversionLossException>(() => result.ThrowIfLoss());
        var rich = RtfReaderAdapter.ReadDocument(document);
        Assert.Contains(rich.Diagnostics, item => item.Code == "RtfStyleReferenceMissing");
    }

    [Fact]
    public void DocumentReaderRtf_RichResult_MapsMetadataLinksFormsTablesAndImagePayloads() {
        RtfDocument document = RtfDocument.Create();
        document.Properties.Title = "Rich RTF";
        document.Properties.Author = "OfficeIMO";
        RtfParagraph headerParagraph = document.AddHeader().AddParagraph("Confidential ");
        headerParagraph.AddText("header portal").Hyperlink(new Uri("https://example.test/header"));
        RtfParagraph paragraph = document.AddParagraph("Portal ");
        paragraph.AddText("open").Hyperlink(new Uri("https://example.test/rtf"));
        RtfNote sourceNote = document.AddNote(RtfNoteKind.Footnote);
        RtfParagraph noteParagraph = sourceNote.AddParagraph("Review note ");
        noteParagraph.AddText("note portal").Hyperlink(new Uri("https://example.test/note"));
        paragraph.AddNoteReference(sourceNote, "1");
        RtfField field = paragraph.AddField("FORMTEXT");
        field.AddText("Ada");
        field.FormFieldData(data => { data.Kind = RtfFormFieldKind.Text; data.Name = "Patient"; data.Protected = true; });
        RtfTable table = document.AddTable(2, 2);
        table.Rows[0].Cells[0].AddParagraph("Name");
        table.Rows[0].Cells[1].AddParagraph("Qty");
        table.Rows[1].Cells[0].AddParagraph("Bandage");
        table.Rows[1].Cells[1].AddParagraph("4");
        RtfImage image = document.AddImage(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }, options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        image.AltText = "Tiny image";

        OfficeDocumentReadResult result = RtfReaderAdapter.ReadDocument(document, "rich.rtf");

        Assert.Equal("Rich RTF", result.Source.Title);
        Assert.Equal("OfficeIMO", result.Source.Author);
        Assert.Contains(result.Links, link => link.Uri == "https://example.test/rtf");
        Assert.Contains(result.Links, link =>
            link.Uri == "https://example.test/header" &&
            link.Location.BlockAnchor?.StartsWith("rtf-header-footer-", StringComparison.Ordinal) == true);
        Assert.Contains(result.Links, link =>
            link.Uri == "https://example.test/note" &&
            link.Location.BlockAnchor?.StartsWith("rtf-note-", StringComparison.Ordinal) == true);
        OfficeDocumentFormField form = Assert.Single(result.Forms);
        Assert.Equal("Patient", form.Name);
        Assert.True(form.IsReadOnly);
        Assert.Equal("Bandage", Assert.Single(result.Tables).Rows[1][0]);
        OfficeDocumentAsset asset = Assert.Single(result.Assets, item => item.Kind == "image");
        Assert.NotNull(asset.PayloadBytes);
        Assert.True(asset.PayloadHashMatches(out _));
        Assert.Contains(result.Visuals, visual => visual.Kind == "image" && visual.PayloadHash == asset.PayloadHash);
        OfficeDocumentBlock header = Assert.Single(result.Blocks, block => block.Kind == "header-footer");
        OfficeDocumentBlock note = Assert.Single(result.Blocks, block => block.Kind == "note");
        Assert.Equal(header.Id, header.Location.BlockAnchor);
        Assert.Equal(note.Id, note.Location.BlockAnchor);
        OfficeDocumentReadResult jsonResult = OfficeDocumentReadResult.Parse(
            RtfReaderAdapter.ReadDocument(document, "rich.rtf").ToJson());
        Assert.Equal(ReaderInputKind.Rtf, jsonResult.Kind);
        Assert.Contains("officeimo.reader.rtf.rich-v5", result.CapabilitiesUsed);
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    public void DocumentReaderRtf_ReadsCurrentTextAndCheckBoxes(ReaderProjection projection) {
        const string Box = @"{\field{\*\fldinst{ FORMCHECKBOX {\*\formfield{\fftype1\ffres1\ffdefres0{\*\ffname Agree}}}}}{\fldrslt }}";
        const string Choice = @"{\field{\*\fldinst{ FORMDROPDOWN {\*\formfield{\fftype2\ffres1\ffdefres2{\*\ffname Fruit}{\*\ffl Apple}{\*\ffl Pear}{\*\ffl Plum}}}}}{\fldrslt }}";
        byte[] file = Encoding.ASCII.GetBytes(@"{\rtf1\ansi{\*\revtbl{Unknown;}{Ann;}}Price {\deleted\revauthdel1 100}{\revised\revauth1 200}\par "
            + Box + @" Agree\par " + Box.Replace("ffres1", "ffres0") + @" Decline\par " + Box.Replace("ffres1", "ffres25").Replace("ffdefres0", "ffdefres1") + @" Default\par "
            + Box.Replace(@"{\fldrslt }", @"{\fldrslt \u9744?}") + @" Stored\par "
            + @"Kept{\deleted\revauthdel1 " + Box + @"}\par Marked" + Box.Replace("{ FORMCHECKBOX", @"{\deleted\revauthdel1  FORMCHECKBOX") + @"\par "
            + @"{\deleted{\field{\*\fldinst\deleted0 EQ Shown}}}\par "
            + Choice + @" pie\par " + Choice.Replace("ffres1", "ffres25") + @" juice\par "
            + @"{\field{\*\fldinst{ FORMTEXT {\*\formfield{\fftype0{\*\ffname Who}{\*\ffdeftext Default}}}}}{\fldrslt Typed}}\par Gone{\deleted\revauthdel1 " + Choice + @"}\par}");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddRtfHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(file, "form.rtf", new ReaderOptions { Projection = projection });

        Assert.Equal(new[] { "Price 200", "\u2612 Agree", "\u2610 Decline", "\u2612 Default", "\u2612 Stored", "Kept", "Marked", "Shown", "Pear pie", "Plum juice", "Typed", "Gone" },
            result.Blocks.Select(block => block.Text.Trim()).Where(text => text.Length > 0));
        if (projection == ReaderProjection.Full) {
            // Fields that a tracked change deleted are left out here as well.
            string[] values = { "true", "false", "true", "true", "Pear", "Plum", "Typed" };
            Assert.Equal(values, result.Forms.Select(form => form.Value));
            Assert.All(result.Chunks, chunk => Assert.Equal(values.Length, chunk.Diagnostics!.FormFieldCount));
            string chunks = string.Join("\n", result.Chunks.Select(chunk => chunk.Text));
            Assert.Contains("Price 200", chunks);
            Assert.Contains("\u2612 Agree", chunks);
        }
    }

    [Fact]
    public void DocumentReaderRtf_RichTables_ApplyRowLimitToTableBlocks() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(3, 1);
        table.Rows[0].Cells[0].AddParagraph("Row 1");
        table.Rows[1].Cells[0].AddParagraph("Row 2");
        table.Rows[2].Cells[0].AddParagraph("Row 3");

        OfficeDocumentReadResult result = RtfReaderAdapter.ReadDocument(
            document,
            "bounded.rtf",
            new ReaderOptions { MaxTableRows = 1 });

        ReaderTable mapped = Assert.Single(result.Tables);
        Assert.Single(mapped.Rows);
        Assert.True(mapped.Truncated);
        OfficeDocumentBlock block = Assert.Single(result.Blocks, item => item.Kind == "table");
        Assert.Contains("Row 1", block.Text, StringComparison.Ordinal);
        Assert.DoesNotContain("Row 2", block.Text, StringComparison.Ordinal);
        Assert.DoesNotContain("Row 3", block.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderRtf_ReadRtfDocument_EmitsParagraphChunks() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Hello RTF reader.");
        document.AddParagraph("Second paragraph.");

        var chunks = RtfReaderAdapter.Read(
            document,
            sourceName: "inline.rtf",
            readerOptions: new ReaderOptions { MaxChars = 8_000 }).Value.ToList();

        Assert.Equal(2, chunks.Count);
        Assert.All(chunks, chunk => {
            Assert.Equal(ReaderInputKind.Rtf, chunk.Kind);
            Assert.Equal("inline.rtf", chunk.Location.Path);
            Assert.False(string.IsNullOrWhiteSpace(chunk.SourceId));
            Assert.False(string.IsNullOrWhiteSpace(chunk.ChunkHash));
            Assert.True(chunk.TokenEstimate.HasValue);
            Assert.Equal("rtf", chunk.Diagnostics?.SourceKind);
        });
        Assert.Contains(chunks, chunk => chunk.Text.Contains("Hello RTF reader.", StringComparison.Ordinal));
        Assert.Contains(chunks, chunk => chunk.Text.Contains("Second paragraph.", StringComparison.Ordinal));
    }

    [Fact]
    public void DocumentReaderRtf_ReadRtfDocument_ExtractsTables() {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(2, 2);
        table.Rows[0].Cells[0].AddParagraph("Name");
        table.Rows[0].Cells[1].AddParagraph("Qty");
        table.Rows[1].Cells[0].AddParagraph("Bandage");
        table.Rows[1].Cells[1].AddParagraph("4");

        ReaderChunk chunk = Assert.Single(RtfReaderAdapter.Read(
            document,
            sourceName: "table.rtf",
            readerOptions: new ReaderOptions { MaxChars = 8_000 }).Value);

        Assert.Equal(ReaderInputKind.Rtf, chunk.Kind);
        Assert.NotNull(chunk.Tables);
        ReaderTable readerTable = Assert.Single(chunk.Tables!);
        Assert.Equal(2, readerTable.TotalRowCount);
        Assert.Equal("Bandage", readerTable.Rows[1][0]);
        Assert.Contains("| Column 1 | Column 2 |", chunk.Markdown, StringComparison.Ordinal);
        Assert.Equal(1, chunk.Diagnostics?.TableCount);
    }

    [Fact]
    public void DocumentReaderRtf_LeavesOutLinksPicturesAndObjectsThatATrackedChangeDeleted() {
        const string Link = @"{\field{\*\fldinst{ HYPERLINK ""https://example.com/#""}}{\fldrslt{Link#}}}";
        const string Picture = @"{\pict\pngblip\picw1\pich1 89504e470d0a1a0a0#}";
        const string Embedded = @"{\object\objemb{\*\objdata 010#}{\result Object#}}";
        const string All = Link + Picture + Embedded;
        byte[] file = Encoding.ASCII.GetBytes(@"{\rtf1\ansi Kept " + All.Replace('#', '1') + @"{\deleted\revauthdel1 Gone " + All.Replace('#', '2') + @"}\par}");

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder().AddRtfHandler(new ReaderRtfOptions {
            LoadOptions = new RtfLoadOptions { ReadEmbeddedObjects = true }
        }).Build().ReadDocument(file, "document.rtf");

        Assert.Equal("Link1", Assert.Single(result.Links).Text);
        Assert.Equal(new[] { (byte)0x01 }, result.Assets.Select(static asset => asset.PayloadBytes![asset.PayloadBytes.Length - 1]).Distinct());
        Assert.Equal(new[] { "embedded-object", "image" }, result.Assets.Select(static asset => asset.Kind).OrderBy(static kind => kind, StringComparer.Ordinal));
        Assert.DoesNotContain("Gone", result.GetText());
    }

    [Fact]
    public void DocumentReaderRtf_Diagnostics_CountsNestedLinksAndFormFields() {
        RtfDocument document = RtfDocument.Create();
        RtfTable outerTable = document.AddTable(1, 1);
        outerTable.Rows[0].Cells[0].AddParagraph("Outer");
        RtfTable nestedTable = outerTable.Rows[0].Cells[0].AddTable(1, 1);
        RtfParagraph cellParagraph = nestedTable.Rows[0].Cells[0].AddParagraph();
        cellParagraph.AddText("Portal").Hyperlink(new Uri("https://example.test/patient/1"));
        RtfField field = cellParagraph.AddField("FORMTEXT");
        field.AddText("Value");
        field.FormFieldData(data => {
            data.Kind = RtfFormFieldKind.Text;
            data.Name = "Patient";
        });

        ReaderChunk chunk = Assert.Single(RtfReaderAdapter.Read(
            document,
            sourceName: "nested.rtf",
            readerOptions: new ReaderOptions { MaxChars = 8_000 }).Value);

        Assert.Equal(1, chunk.Diagnostics?.LinkCount);
        Assert.Equal(1, chunk.Diagnostics?.FormFieldCount);
        Assert.Contains("Portal", chunk.Markdown, StringComparison.Ordinal);
        Assert.Contains("Outer", chunk.Markdown, StringComparison.Ordinal);
        Assert.NotNull(chunk.Tables);
        Assert.Contains("Portal", Assert.Single(chunk.Tables!).Rows[0][0], StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderRtf_BuilderHandler_DispatchesRtfStream() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddRtfHandler().Build();
        string rtf = CreateSampleRtf("Registry RTF");
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(rtf), writable: false);

        var chunks = reader.Enumerate(stream, "registry.rtf").ToList();

        Assert.NotEmpty(chunks);
        Assert.Equal(ReaderInputKind.Rtf, reader.DetectKind("registry.rtf"));
        Assert.Contains(chunks, chunk =>
            chunk.Kind == ReaderInputKind.Rtf &&
            string.Equals(chunk.Location.Path, "registry.rtf", StringComparison.OrdinalIgnoreCase) &&
            chunk.Text.Contains("Registry RTF", StringComparison.Ordinal));
    }

    [Fact]
    public void DocumentReaderRtf_ReadRtfStream_NonSeekable_EnforcesMaxInputBytes() {
        string rtf = CreateSampleRtf("Too much RTF content for this limit.");
        using var stream = new NonSeekableReadStream(Encoding.UTF8.GetBytes(rtf));

        var ex = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => RtfReaderAdapter.Read(
            stream,
            sourceName: "limited.rtf",
            readerOptions: new ReaderOptions { MaxInputBytes = 16 }).Value.ToList());

        Assert.Contains("Input exceeds MaxInputBytes", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ReaderRtfOptions_CloneCopiesNestedReadOptionsIndependently() {
        var options = new ReaderRtfOptions {
            LoadOptions = new RtfLoadOptions { Limits = {
                MaxDepth = 32 },
                WarnOnUnsupportedCodePages = false,
                WarnOnUnsupportedDestinations = false},
            ChunkByBlock = false,
            IncludeHeadersAndFooters = false,
            IncludeNotes = false,
            IncludeImagePlaceholders = false,
            IncludeDiagnostics = false,
            IncludePageLocations = true
        };

        ReaderRtfOptions clone = options.Clone();

        Assert.NotSame(options, clone);
        Assert.NotSame(options.LoadOptions, clone.LoadOptions);
        Assert.Equal(32, clone.LoadOptions?.Limits.MaxDepth);
        Assert.False(clone.ChunkByBlock);
        Assert.False(clone.IncludeHeadersAndFooters);
        Assert.False(clone.IncludeNotes);
        Assert.False(clone.IncludeImagePlaceholders);
        Assert.False(clone.IncludeDiagnostics);
        Assert.True(clone.IncludePageLocations);

        clone.LoadOptions!.Limits.MaxDepth = 64;

        Assert.Equal(32, options.LoadOptions!.Limits.MaxDepth);
        Assert.Equal(64, clone.LoadOptions.Limits.MaxDepth);
    }

    [Fact]
    public void ReaderRtfOptions_Defaults_To_Bounded_Core_Profile() {
        var options = new ReaderRtfOptions();

        Assert.NotNull(options.LoadOptions?.MaxInputBytes);
        Assert.NotNull(options.LoadOptions?.Limits.MaxTokens);
        Assert.False(options.LoadOptions?.ReadEmbeddedObjects);
        Assert.False(options.LoadOptions?.ReadFileReferences);
    }

    [Fact]
    public void DocumentReaderRtf_Reports_Object_And_Shape_Text_Fallback() {
        RtfDocument document = RtfDocument.Create();
        RtfObject rtfObject = document.AddObject(RtfObjectKind.Embedded, new byte[] { 1, 2 });
        rtfObject.Result.AddText("Object text");
        document.AddShape().AddTextBoxParagraph("Shape text");
        var options = ReaderRtfOptions.CreateTrustedProfile();

        RtfConversionResult<IReadOnlyList<ReaderChunk>> conversion = RtfReaderAdapter.Read(document, rtfOptions: options);
        IReadOnlyList<ReaderChunk> chunks = conversion.Value;

        Assert.Contains(chunks, chunk => chunk.Text.Contains("Object text", StringComparison.Ordinal));
        Assert.Contains(chunks, chunk => chunk.Text.Contains("Shape text", StringComparison.Ordinal));
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "ReaderRtfObjectFlattened" && diagnostic.Action == RtfConversionAction.Flattened);
        Assert.Contains(conversion.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "ReaderRtfShapeFlattened" && diagnostic.Action == RtfConversionAction.Flattened);
        Assert.Contains(chunks[0].Warnings!, warning => warning.StartsWith("ReaderRtfObjectFlattened:", StringComparison.Ordinal));
        OfficeDocumentReadResult rich = RtfReaderAdapter.ReadDocument(document, rtfOptions: options);
        Assert.Contains(rich.Diagnostics, diagnostic =>
            diagnostic.Code == "ReaderRtfObjectFlattened" &&
            diagnostic.Category == OfficeDocumentDiagnosticCategory.Content);

        RtfDocument cleanDocument = RtfDocument.Create();
        cleanDocument.AddParagraph("Clean RTF reader operation.");
        RtfConversionResult<IReadOnlyList<ReaderChunk>> clean = RtfReaderAdapter.Read(cleanDocument, rtfOptions: options);

        Assert.DoesNotContain(clean.Report.Diagnostics, diagnostic => diagnostic.Code == "ReaderRtfObjectFlattened");
        Assert.Contains(conversion.Report.Diagnostics, diagnostic => diagnostic.Code == "ReaderRtfObjectFlattened");
    }

    private static string CreateSampleRtf(string text) {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph(text);
        return document.ToRtf();
    }

    private sealed class NonSeekableReadStream : Stream {
        private readonly MemoryStream _inner;

        public NonSeekableReadStream(byte[] bytes) {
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

        public override void Flush() {
        }

        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing) {
                _inner.Dispose();
            }

            base.Dispose(disposing);
        }
    }
}
