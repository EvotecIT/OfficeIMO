namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterDocumentContracts {
    [Fact]
    public void SaveEditedFutureNotebookPreservesUnknownCellAndOutputPayloads() {
        string path = Fixture("test4plus.ipynb");
        using JsonDocument sourceJson = JsonDocument.Parse(File.ReadAllBytes(path));
        using JupyterDocument notebook = JupyterDocument.Load(path);
        Assert.Equal(99, notebook.NbFormatMinor);
        Assert.Equal("future-1", notebook.Cells[0].Id);
        Assert.Equal(JupyterCellKind.Unknown, notebook.Cells[9].Kind);

        notebook.Cells[0].Source = "# A revised overview";
        using JsonDocument saved = JsonDocument.Parse(notebook.ToBytes());
        JsonElement savedCells = saved.RootElement.GetProperty("cells");
        JsonElement sourceCells = sourceJson.RootElement.GetProperty("cells");

        Assert.Equal(99, saved.RootElement.GetProperty("nbformat_minor").GetInt32());
        Assert.True(JsonElement.DeepEquals(sourceJson.RootElement.GetProperty("extra"), saved.RootElement.GetProperty("extra")));
        Assert.Equal("future-1", savedCells[0].GetProperty("id").GetString());
        Assert.Equal("# A revised overview", savedCells[0].GetProperty("source").GetString());
        Assert.True(JsonElement.DeepEquals(sourceCells[9], savedCells[9]));
        Assert.True(JsonElement.DeepEquals(sourceCells[3].GetProperty("outputs"), savedCells[3].GetProperty("outputs")));
        Assert.Contains(savedCells.EnumerateArray(), cell => cell.TryGetProperty("outputs", out JsonElement outputs) &&
            outputs.EnumerateArray().Any(output => output.GetProperty("output_type").GetString() == "future output" &&
                output.GetProperty("some key")[0].GetString() == "some data"));
    }

    [Fact]
    public void LegacyNotebookRequiresExplicitNormalizationAndKeepsHeadingStreamAndMimeAlternatives() {
        using JupyterDocument notebook = JupyterDocument.Load(Fixture("test3.ipynb"));
        Assert.Equal(3, notebook.NbFormat);
        Assert.Equal(9, notebook.Cells.Count);
        Assert.Equal(JupyterCellKind.Markdown, notebook.Cells[0].Kind);
        Assert.Equal("# nbconvert latex test", notebook.Cells[0].Source);
        JupyterOutput stream = Assert.Single(notebook.Cells[3].Outputs);
        Assert.Equal(JupyterOutputKind.Stream, stream.Kind);
        Assert.Equal("stdout", stream.Name);
        Assert.Equal("hello\n", stream.Text);
        JupyterOutput html = Assert.Single(notebook.Cells[5].Outputs);
        Assert.Equal(JupyterOutputKind.ExecuteResult, html.Kind);
        Assert.Contains("text/html", html.Data.Keys);
        Assert.Contains("text/plain", html.Data.Keys);
        Assert.Throws<OfficeConversionException>(() => notebook.ToBytes());

        using JsonDocument output = JsonDocument.Parse(notebook.ToBytes(new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        JsonElement root = output.RootElement;
        Assert.Equal(4, root.GetProperty("nbformat").GetInt32());
        Assert.Equal(5, root.GetProperty("nbformat_minor").GetInt32());
        Assert.Equal("markdown", root.GetProperty("cells")[0].GetProperty("cell_type").GetString());
        JsonElement image = root.GetProperty("cells")[8].GetProperty("outputs")[0];
        Assert.Equal("execute_result", image.GetProperty("output_type").GetString());
        Assert.StartsWith("iVBOR", image.GetProperty("data").GetProperty("image/png").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public void ExplicitLegacyNormalizationPreservesTheEffectiveCodeLanguage() {
        const string source = """
            {
              "nbformat":3,"nbformat_minor":0,"metadata":{},
              "worksheets":[{"cells":[
                {"cell_type":"code","language":"python","metadata":{"language":"csharp"},
                 "input":"print(42)","outputs":[]}
              ]}]
            }
            """;
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(source));
        JupyterCell cell = Assert.Single(notebook.Cells);
        Assert.Equal("python", cell.Language);
        Assert.Equal("csharp", cell.Metadata["language"].GetString());
        cell.SetMetadata("language", JsonSerializer.SerializeToElement("powershell"));
        Assert.Equal("python", cell.Language);

        byte[] normalized = notebook.ToBytes(new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal("powershell", cell.Metadata["language"].GetString());
        using JupyterDocument reopened = JupyterDocument.Load(normalized);
        Assert.Equal(4, reopened.NbFormat);
        JupyterCell reopenedCell = Assert.Single(reopened.Cells);
        Assert.Equal("python", reopenedCell.Language);
        Assert.Equal("python", reopenedCell.Metadata["language"].GetString());
    }

    [Fact]
    public async Task NewNotebookCanBePreparedAndReadThroughCallerOwnedStreams() {
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("# Lab results");
        JupyterCell code = notebook.AddCodeCell("print(42)");
        code.ExecutionCount = 1;
        code.AddOutput(JupyterOutput.CreateStream("stdout", "42\n"));

        using var destination = new AsyncOnlyOutputStream();
        await notebook.SaveAsync(destination);
        Assert.True(destination.CanWrite);
        byte[] bytes = destination.ToArray();
        using JsonDocument json = JsonDocument.Parse(bytes);
        JsonElement root = json.RootElement;
        Assert.Equal(4, root.GetProperty("nbformat").GetInt32());
        JsonElement cell = root.GetProperty("cells")[1];
        Assert.Equal(code.Id, cell.GetProperty("id").GetString());
        Assert.Equal(1, cell.GetProperty("execution_count").GetInt32());
        Assert.Equal("42\n", cell.GetProperty("outputs")[0].GetProperty("text").GetString());

        using var stream = new ForwardOnlyStream(bytes);
        using JupyterDocument loaded = await JupyterDocument.LoadAsync(stream, new JupyterLoadOptions { MaxInputBytes = bytes.Length });
        Assert.Equal("# Lab results", loaded.Cells[0].Source);
        Assert.False(stream.Closed);
    }

    [Fact]
    public async Task SaveAsyncPreservesTheDestinationWriteError() {
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("Unsaved notebook");
        var writeError = new IOException("Destination write failed.");
        using var destination = new AsyncOnlyOutputStream(writeError);

        var error = await Assert.ThrowsAsync<IOException>(() => notebook.SaveAsync(destination));

        Assert.Same(writeError, error);
        Assert.Empty(destination.ToArray());
        Assert.True(destination.CanWrite);
    }

    [Fact]
    public void SavePreservesTheOriginalFlushErrorWithoutRetryingTheStream() {
        using JupyterDocument notebook = JupyterDocument.Create();
        notebook.AddMarkdownCell("Unsaved notebook");
        var flushError = new IOException("Destination flush failed.");
        using var destination = new FailingFlushStream(flushError);

        var error = Assert.Throws<IOException>(() => notebook.Save(destination));

        Assert.Same(flushError, error);
        Assert.True(destination.CanWrite);
    }

    [Fact]
    public void LoadMemorySnapshotsBytesBeforeLazilyReadingCellSource() {
        byte[] bytes = Encoding.UTF8.GetBytes("""
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"id":"memo","cell_type":"markdown","source":["Hello ","world"],"metadata":{}}
            ]}
            """);
        using JupyterDocument notebook = JupyterDocument.Load(bytes);
        Array.Clear(bytes, 0, bytes.Length);
        Assert.Equal("Hello world", Assert.Single(notebook.Cells).Source);
    }

    [Fact]
    public async Task SavePathPreservesExistingDestinationOnNormalizationLossAndCancellation() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-notebook-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string destination = Path.Combine(directory, "published.ipynb");
            File.WriteAllText(destination, "existing file");
#if NET8_0_OR_GREATER
            const UnixFileMode ownerOnly = UnixFileMode.UserRead | UnixFileMode.UserWrite;
            if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(destination, ownerOnly);
#endif
            using JupyterDocument legacy = JupyterDocument.Load(Fixture("test3.ipynb"));
            await Assert.ThrowsAsync<OfficeConversionException>(() => legacy.SaveAsync(destination));
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                legacy.SaveAsync(destination, new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report }, cancellation.Token));
            Assert.Equal("existing file", File.ReadAllText(destination));
            Assert.Single(Directory.EnumerateFiles(directory));

            await legacy.SaveAsync(destination, new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            using JsonDocument saved = JsonDocument.Parse(File.ReadAllBytes(destination));
            Assert.Equal(4, saved.RootElement.GetProperty("nbformat").GetInt32());
            Assert.Single(Directory.EnumerateFiles(directory));
#if NET8_0_OR_GREATER
            if (!OperatingSystem.IsWindows()) {
                Assert.Equal(ownerOnly, File.GetUnixFileMode(destination));
                legacy.Save(destination, new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report });
                Assert.Equal(ownerOnly, File.GetUnixFileMode(destination));
            }
#endif
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData("cells", "MaxCells")]
    [InlineData("totalOutputs", "MaxTotalOutputs")]
    [InlineData("outputsPerCell", "MaxOutputsPerCell")]
    [InlineData("bytes", "MaxInputBytes")]
    public async Task NonseekableLoadRejectsInputsExceedingConfiguredLimits(string limit, string expectedOption) {
        const string content = """
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"cell_type":"code","id":"one","source":"","metadata":{},"execution_count":null,
               "outputs":[{"output_type":"stream","name":"stdout","text":"1"}]},
              {"cell_type":"code","id":"two","source":"","metadata":{},"execution_count":null,
               "outputs":[{"output_type":"stream","name":"stdout","text":"2"}]}
            ]}
            """;
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        var options = new JupyterLoadOptions {
            MaxInputBytes = limit == "bytes" ? bytes.Length - 1 : bytes.Length,
            MaxCells = limit == "cells" ? 1 : 2,
            MaxOutputsPerCell = limit == "outputsPerCell" ? 0 : 1,
            MaxTotalOutputs = limit == "totalOutputs" ? 1 : 2
        };
        using var stream = new ForwardOnlyStream(bytes);
        OfficeLimitExceededException error = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => JupyterDocument.LoadAsync(stream, options));
        Assert.Equal(OfficeLimitOwners.Jupyter, error.Owner);
        Assert.Equal(expectedOption, error.LimitName);
        Assert.Contains(expectedOption, error.Message, StringComparison.Ordinal);
        Assert.False(stream.Closed);
    }

    [Fact]
    public void OlderNotebookGeneratesDeterministicIdsWithoutDisplacingValidOriginals() {
        const string content = """
            {"nbformat":4,"nbformat_minor":2,"metadata":{},"cells":[
              {"cell_type":"markdown","source":"one"},
              {"cell_type":"markdown","id":"cell-1","source":"two"},
              {"cell_type":"markdown","id":"cell-1","source":"three"}
            ]}
            """;
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        using JupyterDocument notebook = JupyterDocument.Load(bytes);
        using JsonDocument json = JsonDocument.Parse(notebook.ToBytes());
        Assert.Equal(5, json.RootElement.GetProperty("nbformat_minor").GetInt32());
        Assert.Equal(new[] { "cell-1-2", "cell-1", "cell-3" }, json.RootElement.GetProperty("cells").EnumerateArray()
            .Select(static cell => cell.GetProperty("id").GetString()));
    }

    private static string Fixture(string fileName) => Path.Combine(AppContext.BaseDirectory, "Fixtures", fileName);

    private sealed class FailingFlushStream(IOException flushError) : MemoryStream {
        private bool _flushAttempted;

        public override void Flush() {
            if (_flushAttempted) throw new InvalidOperationException("The stream was flushed again.");
            _flushAttempted = true;
            throw flushError;
        }
    }

    private sealed class AsyncOnlyOutputStream(Exception? writeError = null) : Stream {
        private readonly MemoryStream _buffer = new();

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => _buffer.CanWrite;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        internal byte[] ToArray() => _buffer.ToArray();
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            writeError != null ? Task.FromException(writeError) : _buffer.WriteAsync(buffer, offset, count, cancellationToken);
        public override Task FlushAsync(CancellationToken cancellationToken) => _buffer.FlushAsync(cancellationToken);
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException("Use WriteAsync.");
        public override void Flush() => throw new NotSupportedException("Use FlushAsync.");
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _buffer.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class ForwardOnlyStream(byte[] bytes) : Stream {
        private readonly MemoryStream _inner = new(bytes, writable: false);
        internal bool Closed { get; private set; }
        public override bool CanRead => !Closed;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            _inner.ReadAsync(buffer, offset, count, cancellationToken);
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            Closed = true;
            base.Dispose(disposing);
        }
    }
}
