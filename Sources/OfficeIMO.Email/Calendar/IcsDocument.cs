using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>A standalone iCalendar stream containing one or more VCALENDAR objects.</summary>
public sealed partial class IcsDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Calendar;

    /// <summary>Releases the document. Its in-memory model holds no open files or streams.</summary>
    public void Dispose() { }

    private const string DefaultProductId = "-//OfficeIMO//OfficeIMO.Email//EN";
    private readonly List<ContentLineComponent> _calendars = new List<ContentLineComponent>();

    /// <summary>Creates a document with one RFC 5545 VCALENDAR object.</summary>
    public static IcsDocument Create(IcsCreateOptions? options = null) {
        string productId = options?.ProductId ?? DefaultProductId;
        var document = new IcsDocument();
        ContentLineComponent calendar = document.AddCalendar();
        calendar.AddProperty("PRODID", productId);
        calendar.AddProperty("VERSION", "2.0");
        return document;
    }

    private IcsDocument() { }

    /// <summary>Ordered VCALENDAR roots. Unknown properties and nested components are retained.</summary>
    public IList<ContentLineComponent> Calendars => _calendars;

    /// <summary>Adds an empty VCALENDAR root.</summary>
    public ContentLineComponent AddCalendar() {
        var calendar = new ContentLineComponent("VCALENDAR");
        _calendars.Add(calendar);
        return calendar;
    }

    /// <summary>Enumerates matching components across every calendar.</summary>
    public IEnumerable<ContentLineComponent> GetComponents(string name, bool recursive = true) {
        foreach (ContentLineComponent calendar in _calendars) {
            if (string.Equals(calendar.Name, name, StringComparison.OrdinalIgnoreCase)) yield return calendar;
            foreach (ContentLineComponent component in calendar.GetComponents(name, recursive)) yield return component;
        }
    }

    /// <summary>Parses an iCalendar stream from text.</summary>
    /// <param name="text">The iCalendar text.</param>
    /// <param name="options">Limits, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the parse.</param>
    public static IcsDocument Parse(string text, ContentLineLoadOptions? options = null, CancellationToken cancellationToken = default) => ContentLineDocumentIO.Load("iCalendar", options, diagnostics => {
        cancellationToken.ThrowIfCancellationRequested();
        return Parse(text, options, diagnostics);
    });

    internal static IcsDocument Parse(string text, ContentLineLoadOptions? options, ICollection<EmailDiagnostic> diagnostics) =>
        FromComponents(ContentLineCodec.Parse(text, (options ?? ContentLineLoadOptions.Defaults).Validated(),
            decodeRfc6868Parameters: false, diagnostics));

    /// <summary>Loads an iCalendar stream from memory.</summary>
    /// <param name="bytes">The encoded iCalendar bytes.</param>
    /// <param name="options">Limits and the source encoding, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static IcsDocument Load(ReadOnlyMemory<byte> bytes, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) => ContentLineDocumentIO.Load("iCalendar", options, diagnostics => {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => FromComponents(ContentLineCodec.Parse(EmailBytes.AsArray(bytes), (options ?? ContentLineLoadOptions.Defaults).Validated(),
            decodeRfc6868Parameters: false, diagnostics)));
    });

    /// <summary>Loads an iCalendar file.</summary>
    public static IcsDocument Load(string path, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        IcsDocument document = Load(ContentLineDocumentIO.Read(path, effective, cancellationToken), effective, cancellationToken);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Loads from a caller-owned stream without closing it.</summary>
    public static IcsDocument Load(Stream stream, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        return Load(ContentLineDocumentIO.Read(stream, effective, cancellationToken), effective, cancellationToken);
    }

    /// <summary>Asynchronously loads an iCalendar file.</summary>
    public static async Task<IcsDocument> LoadAsync(string path, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        IcsDocument document = Load(await ContentLineDocumentIO.ReadAsync(path, effective, cancellationToken)
            .ConfigureAwait(false), effective, cancellationToken);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Asynchronously loads from a caller-owned stream without closing it.</summary>
    public static async Task<IcsDocument> LoadAsync(Stream stream, ContentLineLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ContentLineLoadOptions effective = (options ?? ContentLineLoadOptions.Defaults).Validated();
        return Load(await ContentLineDocumentIO.ReadAsync(stream, effective, cancellationToken)
            .ConfigureAwait(false), effective, cancellationToken);
    }

    /// <summary>Serializes this document to text using the configured output encoding.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public string ToIcs(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ContentLineSaveOptions effective = ContentLineSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var saved = new OfficeSaveReport("iCalendar");
            string text = effective.Encoding.GetString(SerializeCore(effective, saved));
            report = saved.ToStream("iCalendar", Calendars.Count);
            return text;
        });
    }

    /// <summary>Gets the file this document was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("iCalendar", path, options, Calendars.Count, saved => SerializeCore(options, saved), cancellationToken);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("iCalendar", stream, options, Calendars.Count, saved => SerializeCore(options, saved), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("iCalendar", path, options, Calendars.Count, saved => SerializeCore(options, saved), cancellationToken).ConfigureAwait(false);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = ContentLineSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("iCalendar", stream, options, Calendars.Count, saved => SerializeCore(options, saved), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(ContentLineSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = ContentLineSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(SerializeCore(options, new OfficeSaveReport("iCalendar")), options);
    }

    private byte[] SerializeCore(ContentLineSaveOptions options, OfficeSaveReport saved) {
        ValidateCalendars(_calendars);
        return ContentLineCodec.Serialize(_calendars, options, "iCalendar", saved,
            calendar => UsesRfc6868(calendar)
                ? ContentLineParameterEncoding.Rfc6868
                : ContentLineParameterEncoding.Legacy);
    }

    private static IcsDocument FromComponents(IReadOnlyList<ContentLineComponent> components) {
        ValidateCalendars(components);
        var document = new IcsDocument();
        foreach (ContentLineComponent component in components) {
            if (UsesRfc6868(component)) ContentLineCodec.DecodeRfc6868Parameters(component);
            document._calendars.Add(component);
        }
        return document;
    }

    private static bool UsesRfc6868(ContentLineComponent calendar) {
        ContentLineProperty? version = calendar.GetFirstProperty("VERSION");
        return version == null || !string.Equals(
            version.Value.Trim(), "1.0", StringComparison.OrdinalIgnoreCase);
    }

    private static void ValidateCalendars(IEnumerable<ContentLineComponent> calendars) {
        int count = 0;
        foreach (ContentLineComponent calendar in calendars) {
            count++;
            if (!string.Equals(calendar.Name, "VCALENDAR", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException(
                    "The iCalendar stream contains a non-VCALENDAR root component.");
        }
        if (count == 0) throw new InvalidDataException(
            "The iCalendar document does not contain a calendar.");
    }
}

/// <summary>The product identifier for <see cref="IcsDocument.Create(IcsCreateOptions?)"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IcsCreateOptions {
    /// <summary>The calendar's <c>PRODID</c>. Defaults to the OfficeIMO product identifier.</summary>
    public string ProductId { get; set; } = "-//OfficeIMO//OfficeIMO.Email//EN";
}
