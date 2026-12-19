namespace OfficeIMO.Bibliography.Tests;

public sealed class BibliographyIoAndSafetyTests {
    [Fact]
    public async Task Async_stream_round_trip_preserves_utf8_bom_bytes() {
        byte[] preamble = new UTF8Encoding(true).GetPreamble();
        byte[] body = Encoding.UTF8.GetBytes("@book{x,title={BOM source}}");
        byte[] source = preamble.Concat(body).ToArray();
        using var input = new MemoryStream(source);

        BibliographyDocument read = await BibliographyDocument.LoadAsync(input, new BibliographyLoadOptions { Format = BibliographyFormat.BibTex });
        using var output = new MemoryStream();
        BibliographyConversionReport written = await read.SaveAsync(output);

        Assert.False(written.HasLoss);
        Assert.Equal(source, output.ToArray());
    }

    [Fact]
    public void EndNote_xml_declaration_matches_selected_encoding_and_reopens_from_bytes() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.EndNoteXml });
        document.AddItem(new BibliographyItem { Key = "1", Type = BibliographyItemType.Book, Title = "Unicode Łódź" });
        var options = new BibliographySaveOptions { Format = BibliographyFormat.EndNoteXml, Mode = BibliographyWriterMode.Canonical, Encoding = new UnicodeEncoding(false, true, true) };

        BibliographyWriteResult result = document.Write(options);
        BibliographyDocument reopened = BibliographyDocument.Load(new MemoryStream(result.Bytes), new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });

        Assert.Contains("encoding=\"utf-16\"", result.Content, StringComparison.OrdinalIgnoreCase);
        Assert.Equal("Unicode Łódź", Assert.Single(reopened.Items).Title);
    }



    [Fact]
    public void EndNote_materialization_observes_cancellation() {
        string source = "<xml><padding>" + new string('x', 16 * 1024 * 1024) + "</padding><records /></xml>";
        var options = new BibliographyLoadOptions { MaxValueLength = 20 * 1024 * 1024 };
        BibliographyCancellationTest.AssertObserved(token => BibliographyDocument.Parse(source, BibliographyTestOptions.WithFormat(options, BibliographyFormat.EndNoteXml), token));
    }

    [Fact]
    public async Task Stream_saves_replace_seekable_contents_and_rewind() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.CslJson });
        document.AddItem(new BibliographyItem { Key = "x", Type = BibliographyItemType.Book, Title = "Replacement" });
        var options = new BibliographySaveOptions { Mode = BibliographyWriterMode.Canonical };

        using var syncStream = new MemoryStream();
        syncStream.Write(new byte[4096], 0, 4096);
        syncStream.Position = 2000;
        document.Save(syncStream, options);

        Assert.Equal(0, syncStream.Position);
        Assert.Equal(document.ToBytes(options), syncStream.ToArray());
        Assert.False(BibliographyDocument.Load(syncStream, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).HasErrors);

        using var asyncStream = new MemoryStream();
        asyncStream.Write(new byte[4096], 0, 4096);
        await document.SaveAsync(asyncStream, options);

        Assert.Equal(0, asyncStream.Position);
        Assert.Equal(document.ToBytes(options), asyncStream.ToArray());
        Assert.False(BibliographyDocument.Load(asyncStream, new BibliographyLoadOptions { Format = BibliographyFormat.CslJson }).HasErrors);
    }



    [Fact]
    public void Stream_byte_limit_is_enforced_before_decoding() {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("@book{x,title={too long}}"));
        var options = new BibliographyLoadOptions { MaxInputBytes = 8 };

        Assert.Throws<OfficeLimitExceededException>(() => BibliographyDocument.Load(stream, BibliographyTestOptions.WithFormat(options, BibliographyFormat.BibTex)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Precancelled_stream_load_does_not_read_or_report_a_size_limit(bool asynchronous) {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes("prefix@book{x,title={too long}}"));
        stream.Position = 6;
        var options = new BibliographyLoadOptions { MaxInputBytes = 8 };
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        if (asynchronous) {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                BibliographyDocument.LoadAsync(stream, BibliographyTestOptions.WithFormat(options, BibliographyFormat.BibTex), cancellationToken: cancellation.Token));
        } else {
            Assert.ThrowsAny<OperationCanceledException>(() =>
                BibliographyDocument.Load(stream, BibliographyTestOptions.WithFormat(options, BibliographyFormat.BibTex), cancellationToken: cancellation.Token));
        }

        Assert.True(stream.CanRead);
        Assert.Equal(6, stream.Position);
    }

    [Fact]
    public void Unknown_path_extension_uses_bounded_content_detection() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-bibliography-" + Guid.NewGuid().ToString("N") + ".data");
        try {
            File.WriteAllText(path, "TY  - BOOK\nID  - detected\nTI  - Detected path\nER  -\n");
            BibliographyDocument result = BibliographyDocument.Load(path);
            Assert.Equal(BibliographyFormat.Ris, result.SourceFormat);
            Assert.Equal("Detected path", Assert.Single(result.Items).Title);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void Item_limit_returns_diagnostic_and_bounded_partial_model() {
        var options = new BibliographyLoadOptions { MaxItemCount = 1 };
        BibliographyDocument result = BibliographyDocument.Parse("@book{a,title={a}}\n@book{b,title={b}}", BibliographyTestOptions.WithFormat(options, BibliographyFormat.BibTex));

        Assert.True(result.HasErrors);
        Assert.Single(result.Items);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "BIBLIM001");
    }

    [Fact]
    public void Nested_value_limit_returns_diagnostic() {
        var options = new BibliographyLoadOptions { MaxValueCount = 3 };
        BibliographyDocument result = BibliographyDocument.Parse("[{\"id\":\"x\",\"author\":[{\"family\":\"Doe\",\"given\":\"Jane\"}]}]", BibliographyTestOptions.WithFormat(options, BibliographyFormat.CslJson));

        Assert.True(result.HasErrors);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "BIBLIM001");
    }

    [Fact]
    public void EndNote_xml_nesting_limit_returns_diagnostic() {
        var options = new BibliographyLoadOptions { MaxNestingDepth = 3 };

        BibliographyDocument result = BibliographyDocument.Parse("<xml><records><record><titles><title>x</title></titles></record></records></xml>", BibliographyTestOptions.WithFormat(options, BibliographyFormat.EndNoteXml));

        Assert.True(result.HasErrors);
        Assert.Empty(result.Items);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "BIBLIM001");
    }

    [Fact]
    public void Strict_writers_reject_required_safety_approximations() {
        var document = BibliographyDocument.Create(new BibliographyCreateOptions { Format = BibliographyFormat.CslJson });
        document.AddItem(new BibliographyItem { Key = "x", Type = BibliographyItemType.Book, Title = "invalid\u0001xml" });

        BibliographyConversionLossException xml = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Format = BibliographyFormat.EndNoteXml, Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Contains(xml.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV210");

        document.Items[0].Title = "unbalanced { brace";
        BibliographyConversionLossException bib = Assert.Throws<BibliographyConversionLossException>(() => document.Write(new BibliographySaveOptions { Format = BibliographyFormat.BibLatex, Mode = BibliographyWriterMode.Canonical, LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Contains(bib.Report.Diagnostics, diagnostic => diagnostic.Code == "BIBCONV211");
    }

    [Fact]
    public void EndNote_xml_prohibits_dtd_processing() {
        const string xml = "<!DOCTYPE xml [<!ENTITY xxe SYSTEM 'file:///etc/passwd'>]><xml><records><record><rec-number>1</rec-number><titles><title>&xxe;</title></titles></record></records></xml>";

        BibliographyDocument result = BibliographyDocument.Parse(xml, new BibliographyLoadOptions { Format = BibliographyFormat.EndNoteXml });

        Assert.True(result.HasErrors);
        Assert.Empty(result.Items);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "BIBEND002");
    }

    [Theory]
    [InlineData("[]", BibliographyFormat.CslJson)]
    [InlineData("invalid", BibliographyFormat.BibLatex)]
    public void Cancellation_is_observed(string source, BibliographyFormat format) {
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => BibliographyDocument.Parse(source, new BibliographyLoadOptions { Format = format }, cancellationToken: cancellation.Token));
    }


    [Fact]
    public void Structurally_incomplete_bib_input_is_an_error() {
        BibliographyDocument read = BibliographyDocument.Parse("@book{x,title={unterminated", new BibliographyLoadOptions { Format = BibliographyFormat.BibTex });

        Assert.True(read.HasErrors);
        Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "BIBBIB007" && diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }
}
