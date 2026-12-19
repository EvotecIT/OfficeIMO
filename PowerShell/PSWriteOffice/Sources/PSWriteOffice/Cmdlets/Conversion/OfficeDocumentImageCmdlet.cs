using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

/// <summary>Shared native image orchestration with provider admission before background work or publication.</summary>
public abstract class OfficeDocumentImageCmdlet : AsyncPSCmdlet {
    private readonly List<Source> _sources = new();
    /// <summary>Gets or sets wildcard input paths.</summary>
    public abstract string[] Path { get; set; }
    /// <summary>Gets or sets literal input paths.</summary>
    public abstract string[] LiteralPath { get; set; }
    /// <summary>Gets or sets a caller-owned native document.</summary>
    public abstract object Document { get; set; }
    /// <summary>Gets or sets literal markup input.</summary>
    public abstract string Text { get; set; }
    /// <summary>Gets or sets the markup source format.</summary>
    public abstract string From { get; set; }
    /// <summary>Gets whether this command publishes image files.</summary>
    protected abstract bool WritesFiles { get; }
    /// <summary>Gets the exact single-image destination, when selected.</summary>
    protected virtual string? ImageOutputPath => null;
    /// <summary>Gets the destination directory for a batch.</summary>
    protected virtual string? ImageOutputDirectory => null;
    /// <summary>Gets whether an existing image must remain unchanged.</summary>
    protected virtual bool PreventOverwrite => false;
    /// <summary>Gets whether a taken image name is replaced by a numbered one.</summary>
    protected virtual bool RenameOutputs => false;
    /// <summary>Whether rendered images go to the pipeline.</summary>
    protected virtual bool ReturnsImages => true;

    /// <summary>Output image encoding. File destinations infer it when omitted.</summary>
    [Parameter]
    public OfficeImageExportFormat Format { get; set; } = OfficeImageExportFormat.Png;
    /// <summary>One-based caller-ordered pages, slides or diagram pages; defaults to all.</summary>
    public abstract OfficePageRange? Page { get; set; }
    /// <summary>Excel worksheets selected by name, one-based position or native sheet object.</summary>
    public abstract OfficeSheetSelector[]? Sheet { get; set; }
    /// <summary>A1 range within the selected Excel sheets.</summary>
    public abstract string? Range { get; set; }
    /// <summary>Chart name within the selected Excel sheets, a Word document or PowerPoint slides. Cannot be combined with Range.</summary>
    public abstract string? Chart { get; set; }
    /// <summary>Image resolution in dots per inch, the same as Scale times 96; omitted values retain native options.</summary>
    [Parameter]
    [ValidateRange(double.Epsilon, double.MaxValue)]
    public double Dpi { get; set; }
    /// <summary>Image scale, where 1 is 96 DPI in every format; omitted values retain native options.</summary>
    [Parameter]
    public double Scale { get; set; } = 1D;
    /// <summary>Image background, including Transparent.</summary>
    [Parameter]
    [OfficeColorTransformation]
    public OfficeColor BackgroundColor { get; set; }
    /// <summary>Native image/load options or hashtables, routed to the selected source formats.</summary>
    [Parameter]
    public object[]? Options { get; set; }
    /// <summary>Password used only when opening encrypted source files.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }
    /// <summary>Maximum number of input files processed concurrently.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathSheet")]
    [Parameter(ParameterSetName = "PathRange")]
    [Parameter(ParameterSetName = "PathChart")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathSheet")]
    [Parameter(ParameterSetName = "LiteralPathRange")]
    [Parameter(ParameterSetName = "LiteralPathChart")]
    [ValidateRange(1, 32)]
    public int ThrottleLimit { get; set; } = 4;

    /// <inheritdoc />
    protected override Task ProcessRecordAsync() {
        if (ParameterSetName.StartsWith("Text", StringComparison.Ordinal)) {
            var from = OfficeFormatSelection.Parse(From)!;
            if (!(from.Family == OfficeDocumentFormat.Html || from.Matches(".html")))
                throw new PSArgumentException("Text image input requires From Html.");
            _sources.Add(new Source(null, null, Text, OfficeDocumentFormat.Html));
        } else if (ParameterSetName.StartsWith("Document", StringComparison.Ordinal)) {
            if (OfficePath.GetPipelineLiteralPaths(Document) is { } paths) AddPaths(paths, literal: true);
            else {
                object native = OfficeArgumentValue.Unwrap(Document)!;
                _sources.Add(new Source(null, native, null, OfficeDocumentImageSource.Format(native)));
            }
        } else AddPaths(ParameterSetName.StartsWith("LiteralPath", StringComparison.Ordinal) ? LiteralPath : Path,
            ParameterSetName.StartsWith("LiteralPath", StringComparison.Ordinal));
        return Task.CompletedTask;
    }

    private void AddPaths(IEnumerable<string> inputs, bool literal) {
        foreach (string input in inputs) {
            try {
                foreach (string path in OfficePath.ResolveInput(SessionState, input, literal, allowDirectory: false,
                    (error, item) => WriteError(OfficeError.Create(error, "input-unreadable", item))))
                    _sources.Add(new Source(path, null, null, OfficeDocumentImageSource.Format(path)));
            } catch (ArgumentException error) {
                ThrowTerminatingError(OfficeError.Create(error, "invalid-argument", input, ErrorCategory.InvalidArgument));
            } catch (Exception error) when ((error is IOException or RuntimeException or UnauthorizedAccessException)
                && error is not (ActionPreferenceStopException or PipelineStoppedException)) {
                WriteError(OfficeError.Create(error, "input-unreadable", input));
            }
        }
    }

    /// <inheritdoc />
    protected override async Task EndProcessingAsync() {
        if (_sources.Count == 0) return;
        bool single = ImageOutputPath != null;
        if (single && _sources.Count != 1) throw new PSArgumentException("OutputPath requires exactly one input and one image; use OutputDirectory for a batch.");
        var formats = _sources.Select(source => source.Format).Distinct().ToArray();
        if ((Sheet != null || Range != null) && formats.Any(format => format != OfficeDocumentFormat.Excel))
            throw new PSArgumentException("Sheet and Range require Excel sources.");
        if (Chart != null && formats.Any(format => format is not (OfficeDocumentFormat.Excel or OfficeDocumentFormat.Word or OfficeDocumentFormat.PowerPoint)))
            throw new PSArgumentException("Chart requires Excel, Word or PowerPoint sources.");
        if (Page != null && formats.Contains(OfficeDocumentFormat.Excel)) throw new PSArgumentException("Use Sheet to select Excel worksheets.");
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Dpi)) && MyInvocation.BoundParameters.ContainsKey(nameof(Scale)))
            throw new PSArgumentException("Dpi and Scale set the same resolution; supply one of them.");
        bool hasPassword = MyInvocation.BoundParameters.ContainsKey(nameof(Password));
        if (hasPassword && (_sources.Any(source => source.Document != null || source.Text != null)
            || formats.Any(format => format is OfficeDocumentFormat.Html or OfficeDocumentFormat.Visio)))
            throw new PSArgumentException("Password applies only to encrypted Word, Excel, PowerPoint or PDF input files.");
        string? outputPath = ImageOutputPath == null ? null : OfficePath.ResolveOutput(SessionState, ImageOutputPath, directory: false);
        string? outputDirectory = ImageOutputDirectory == null ? null : OfficePath.ResolveOutput(SessionState, ImageOutputDirectory, directory: true);
        OfficeImageExportFormat encoding = ResolveEncoding(outputPath);
        if (outputPath != null) outputPath = WithImageExtension(outputPath, encoding);
        var engine = (EngineIntrinsics)SessionState.PSVariable.GetValue("ExecutionContext");
        OfficeDocumentImageOptions options = OfficeDocumentImageOptions.Capture(engine, Options, formats);
        foreach (OfficeDocumentFormat format in formats) {
            OfficeImageExportOptions image = options.Image(format);
            image.Format = encoding;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(Dpi))) image.Scale = Dpi / 96D;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(Scale))) image.Scale = Scale;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(BackgroundColor))) image.BackgroundColor = BackgroundColor;
            if (single) image.MaxOutputs = Math.Min(image.MaxOutputs, 1);
            image.Validate();
            if (format == OfficeDocumentFormat.Html && encoding is not (OfficeImageExportFormat.Png or OfficeImageExportFormat.Jpeg
                or OfficeImageExportFormat.Svg or OfficeImageExportFormat.Tiff or OfficeImageExportFormat.Webp))
                throw new PSArgumentException("The native HTML exporter does not support this image encoding.");
        }
        if (hasPassword && Password != null) {
            string password = Password.ToPlainText()!;
            options.WordLoad.Password = password; options.ExcelLoad.Password = password;
            options.PowerPointLoad.Password = password; options.PdfLoad = options.PdfLoad.Clone(maxInputBytes: null, passwordOverride: password);
        }
        var request = new RenderRequest(encoding, Page, Sheet?.ToArray(), Range, Chart, outputPath, outputDirectory, WritesFiles,
            PreventOverwrite ? OfficeFileConflictPolicy.Fail : RenameOutputs ? OfficeFileConflictPolicy.Rename : OfficeFileConflictPolicy.Replace);
        if (request.Save && PreventOverwrite && RenameOutputs) throw new PSArgumentException("NoClobber and AutoRename cannot be combined.");
        IReadOnlyList<Source> sources = _sources;
        if (request.Save && outputDirectory != null) {
            // The same file selected twice is one input, as in a conversion batch.
            var seen = new HashSet<string>(OfficeFile.PathComparer);
            sources = _sources.Where(source => source.Path == null || seen.Add(source.Path)).ToArray();
            request.Stems = new OfficeOutputStems(outputDirectory, RenameOutputs);
            for (int index = 0; index < sources.Count; index++) {
                Source source = sources[index];
                source.Preferred = OfficeFile.ToSafeFileName(System.IO.Path.GetFileNameWithoutExtension(
                    source.Path ?? (source.Document == null ? "source.html" : OfficeLiveDocumentSource.Create(source.Document).Path ?? "source")));
                source.Name = source.Path ?? source + " (input " + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + ")";
                source.Stem = request.Stems.Claim(source.Name, source.Preferred);
            }
        }
        if (request.Save && !ShouldProcess(outputPath ?? outputDirectory, "Export document images")) return;
        if (sources.All(source => source.Path != null)) {
            await OfficeBatch.RunAsync(sources, async (source, token) => {
                await RenderAsync(source, options.Clone(), request, token).ConfigureAwait(false);
                return null;
            }, single ? 1 : ThrottleLimit, CancelToken, this, "Render document images", "image-export-failed");
        } else {
            // Caller-owned native objects are never disposed or rendered concurrently.
            foreach (Source source in sources) {
                CancelToken.ThrowIfCancellationRequested();
                await RenderAsync(source, options.Clone(), request, CancelToken);
            }
        }
    }

    private OfficeImageExportFormat ResolveEncoding(string? outputPath) {
        OfficeImageExportFormat[] supported = (OfficeImageExportFormat[])Enum.GetValues(typeof(OfficeImageExportFormat));
        OfficeImageExportFormat? inferred = outputPath == null ? null
            : supported.Where(format => format.HasFileExtension(System.IO.Path.GetExtension(outputPath))).Select(format => (OfficeImageExportFormat?)format).SingleOrDefault();
        if (outputPath != null && !string.IsNullOrEmpty(System.IO.Path.GetExtension(outputPath)) && inferred == null) throw new PSArgumentException("OutputPath must have a supported image extension.");
        if (!Enum.IsDefined(typeof(OfficeImageExportFormat), Format))
            throw new PSArgumentException("The selected image encoding is not supported.");
        if (inferred.HasValue && MyInvocation.BoundParameters.ContainsKey(nameof(Format)) && inferred != Format)
            throw new PSArgumentException("Format and OutputPath extension must match.");
        return inferred ?? Format;
    }

    private async Task RenderAsync(Source source, OfficeDocumentImageOptions options, RenderRequest request, CancellationToken token) {
        object? owned = null;
        try {
            object document = source.Document ?? (source.Path != null
                ? owned = await OfficeDocumentImageSource.LoadAsync(source.Path, source.Format, options, token).ConfigureAwait(false)
                : HtmlConversionDocument.Parse(source.Text!, options.HtmlLoad, token));
            IReadOnlyList<OfficeImageExportResult> images = OfficeDocumentImageRenderer.Render(document, request.Encoding,
                options, request.Pages, request.Sheets, request.Range, request.Chart, token);
            if (request.OutputPath != null && images.Count != 1) throw new PSArgumentException("OutputPath requires exactly one image; use Page or OutputDirectory.");
            string[]? paths = !request.Save ? null : request.OutputPath != null ? new[] { request.OutputPath }
                : request.Stems!.Files(source.Name, source.Preferred, source.Stem, stem => images.Select((image, index) =>
                    stem + "-" + Suffix(source, request, images, index) + request.Encoding.GetFileExtension()));
            for (int index = 0; index < images.Count; index++) {
                token.ThrowIfCancellationRequested();
                if (paths == null) { WriteObject(images[index]); continue; }
                OfficeConversionReport saved = images[index].Save(paths[index], new OfficeImageExportOptions { FileConflict = request.Conflict }, token);
                if (ReturnsImages) WriteObject(WithOutputPath(images[index], saved));
            }
        } finally { (owned as IDisposable)?.Dispose(); }
    }

    /// <summary>Adds the format's extension to a path without one and refuses an extension of another format.</summary>
    private static string WithImageExtension(string path, OfficeImageExportFormat format) {
        string extension = System.IO.Path.GetExtension(path);
        if (string.IsNullOrEmpty(extension)) return path + format.GetFileExtension();
        if (!format.HasFileExtension(extension))
            throw new PSArgumentException("Output path extension '" + extension + "' does not match the selected " + format + " format. Use "
                + format.GetFileExtension() + " or omit the extension.");
        return path;
    }

    /// <summary>Returns the image with an OutputPath property naming the file the save wrote.</summary>
    private static PSObject WithOutputPath(OfficeImageExportResult image, OfficeConversionReport report) {
        var item = PSObject.AsPSObject(image);
        item.Properties.Add(new PSNoteProperty("OutputPath", report.OutputPath));
        return item;
    }

    private static string Suffix(Source source, RenderRequest request, IReadOnlyList<OfficeImageExportResult> images, int index) {
        OfficeImageExportResult image = images[index];
        string number = (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (source.Format == OfficeDocumentFormat.Excel && (request.Range != null || request.Chart != null))
            return OfficeFile.ToSafeFileName((image.Source ?? image.Name ?? number).Replace('!', '-'));
        if (request.Chart == null) return number;
        return images.Count == 1 ? OfficeFile.ToSafeFileName(image.Name ?? number)
            : OfficeFile.ToSafeFileName(image.Name ?? "Chart", 119 - number.Length) + "-" + number;
    }

    private sealed class RenderRequest {
        internal RenderRequest(OfficeImageExportFormat encoding, OfficePageRange? pages, OfficeSheetSelector[]? sheets,
            string? range, string? chart, string? outputPath, string? outputDirectory, bool save, OfficeFileConflictPolicy conflict) {
            Encoding = encoding; Pages = pages; Sheets = sheets; Range = range; Chart = chart;
            OutputPath = outputPath; OutputDirectory = outputDirectory; Save = save; Conflict = conflict;
        }
        internal OfficeImageExportFormat Encoding { get; }
        internal OfficePageRange? Pages { get; }
        internal OfficeSheetSelector[]? Sheets { get; }
        internal string? Range { get; }
        internal string? Chart { get; }
        internal string? OutputPath { get; }
        internal string? OutputDirectory { get; }
        internal bool Save { get; }
        internal OfficeFileConflictPolicy Conflict { get; }
        internal OfficeOutputStems? Stems { get; set; }
    }

    private sealed class Source {
        internal Source(string? path, object? document, string? text, OfficeDocumentFormat format) { Path = path; Document = document; Text = text; Format = format; }
        internal string? Path { get; }
        internal object? Document { get; }
        internal string? Text { get; }
        internal OfficeDocumentFormat Format { get; }
        internal string Name { get; set; } = string.Empty;
        internal string Preferred { get; set; } = string.Empty;
        internal string Stem { get; set; } = string.Empty;
        public override string ToString() => Path ?? Format + (Document == null ? " text" : " document");
    }
}
