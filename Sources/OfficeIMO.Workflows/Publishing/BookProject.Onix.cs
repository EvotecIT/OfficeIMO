using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;
using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using System.Xml.Schema;

namespace OfficeIMO.Workflows;

public sealed partial class BookProject {
    /// <summary>Namespace of the supported ONIX 3.1 reference-tag export profile.</summary>
    public const string OnixNamespace = "http://ns.editeur.org/onix/3.1/reference";

    /// <summary>
    /// Exports a single-product digital-download ONIX bibliographic record, validated against a caller-supplied
    /// compiled schema set. The schema must declare ONIXMessage in the ONIX 3.1 reference namespace.
    /// Callers own schema provenance and must not mutate the schema set during export.
    /// The result retains the exact validated EPUB from which the title and selected ISBN were obtained.
    /// This is a complete-record notification, not a block update; commercial fields require explicit caller assertions.
    /// </summary>
    public BookOnixExportResult ExportOnix(BookOnixProductMetadata metadata, XmlSchemaSet schemas,
        EpubSaveOptions? epubOptions = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(metadata);
        ArgumentNullException.ThrowIfNull(schemas);
        cancellationToken.ThrowIfCancellationRequested();
        BookOnixMessage.RequireSchema(schemas);
        string notification = metadata.Notification switch {
            BookOnixNotification.Early => "01", BookOnixNotification.Advance => "02", BookOnixNotification.Confirmed => "03",
            _ => throw new ArgumentOutOfRangeException(nameof(metadata.Notification))
        };
        RequireOnixText(metadata.SenderName, nameof(metadata.SenderName));
        RequireOnixText(metadata.RecordReference, nameof(metadata.RecordReference));
        RequireOnixText(metadata.IdentifierId, nameof(metadata.IdentifierId));
        RequireOnixText(metadata.PublisherName, nameof(metadata.PublisherName));
        RequireOnixLanguageCode(metadata.LanguageCode, nameof(metadata.LanguageCode));
        if (metadata.TitleId != null) RequireOnixText(metadata.TitleId, nameof(metadata.TitleId));
        if (metadata.Subtitle != null) RequireOnixText(metadata.Subtitle, nameof(metadata.Subtitle));
        XNamespace onix = OnixNamespace;
        IReadOnlyList<XElement> contributorElements = BuildOnixContributors(metadata.Contributors,
            metadata.NoContributors, requireDeclaration: true, cancellationToken);

        OnixCommercialParts commercial = BuildOnixCommercial(metadata.Commercial, metadata.PublicationDate, cancellationToken);
        IReadOnlyList<XElement> accessibility = BuildOnixAccessibility(metadata.Accessibility, cancellationToken);
        IReadOnlyList<XElement> subjects = BuildOnixSubjects(metadata.Subjects, cancellationToken);
        IReadOnlyList<XElement> alternativeTitles = BuildOnixAlternativeTitles(metadata.AlternativeTitles, cancellationToken);
        IReadOnlyList<XElement> edition = BuildOnixEdition(metadata.Edition, cancellationToken);
        IReadOnlyList<XElement> collections = BuildOnixCollections(metadata, cancellationToken);
        IReadOnlyList<XElement> audience = BuildOnixAudience(metadata.Audience, cancellationToken);
        XElement? collateral = BuildOnixCollateral(metadata.CollateralTexts, metadata.SupportingResources, contributorElements, cancellationToken);
        EpubWriteResult publication = WriteEpub(epubOptions ?? new EpubSaveOptions(), cancellationToken);
        // Inspect the actual exported metadata, including any writer normalization, without rereading chapters.
        XDocument package;
        using (var input = new MemoryStream(publication.Bytes, false))
        using (var archive = new ZipArchive(input, ZipArchiveMode.Read)) {
            var entry = archive.GetEntry(_publication.PackagePath)
                ?? throw new InvalidDataException("The exported EPUB does not contain its selected package.");
            byte[] bytes = Read(entry, MaximumDeliveryMetadataBytes, cancellationToken);
            using var packageStream = new MemoryStream(bytes, false);
            using var reader = XmlReader.Create(packageStream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            package = XDocument.Load(reader);
        }
        XNamespace opf = "http://www.idpf.org/2007/opf", dc = "http://purl.org/dc/elements/1.1/";
        XElement metadataElement = package.Root!.Element(opf + "metadata")!;
        XElement titleRecord = metadata.TitleId == null ? metadataElement.Elements(dc + "title").First() :
            metadataElement.Elements(dc + "title").SingleOrDefault(e => (string?)e.Attribute("id") == metadata.TitleId)
                ?? throw new ArgumentException("The selected title does not exist in the exported package.", nameof(metadata.TitleId));
        string title = titleRecord.Value;
        RequireOnixText(title, "title");
        XElement identifier = metadataElement.Elements(dc + "identifier").SingleOrDefault(e => (string?)e.Attribute("id") == metadata.IdentifierId)
            ?? throw new ArgumentException("The selected ISBN identifier does not exist in the exported package.", nameof(metadata.IdentifierId));
        string isbn = OfficeIsbn.Normalize(identifier.Value, isbn13: true);

        var titleElement = new XElement(onix + "TitleElement", new XElement(onix + "TitleElementLevel", "01"),
            BuildOnixTitleText(title, metadata.TitleSorting));
        if (metadata.Subtitle != null) titleElement.Add(new XElement(onix + "Subtitle", metadata.Subtitle));
        var descriptive = new XElement(onix + "DescriptiveDetail",
            new XElement(onix + "ProductComposition", "00"), new XElement(onix + "ProductForm", "ED"),
            new XElement(onix + "ProductFormDetail", "E101"),
            accessibility, collections,
            new XElement(onix + "TitleDetail", new XElement(onix + "TitleType", "01"), titleElement));
        descriptive.Add(alternativeTitles);
        descriptive.Add(contributorElements);
        descriptive.Add(edition);
        descriptive.Add(new XElement(onix + "Language", new XElement(onix + "LanguageRole", "01"),
            new XElement(onix + "LanguageCode", metadata.LanguageCode)));
        descriptive.Add(subjects);
        descriptive.Add(audience);
        var publishing = new XElement(onix + "PublishingDetail", new XElement(onix + "Publisher",
            new XElement(onix + "PublishingRole", "01"), new XElement(onix + "PublisherName", metadata.PublisherName)));
        if (commercial.Status != null) publishing.Add(commercial.Status);
        if (metadata.PublicationDate is { } date) publishing.Add(new XElement(onix + "PublishingDate",
            new XElement(onix + "PublishingDateRole", "01"),
            new XElement(onix + "Date", new XAttribute("dateformat", "00"), FormatOnixDate(date))));
        publishing.Add(commercial.Rights);
        var message = new XDocument(new XElement(onix + "ONIXMessage", new XAttribute("release", "3.1"),
            new XElement(onix + "Header", new XElement(onix + "Sender", new XElement(onix + "SenderName", metadata.SenderName)),
                new XElement(onix + "SentDateTime", metadata.SentAt.UtcDateTime.ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture))),
            new XElement(onix + "Product", new XElement(onix + "RecordReference", metadata.RecordReference),
                new XElement(onix + "NotificationType", notification),
                new XElement(onix + "ProductIdentifier", new XElement(onix + "ProductIDType", "15"), new XElement(onix + "IDValue", isbn)),
                descriptive, collateral, publishing, commercial.Supplies)));
        byte[] onixBytes = BookOnixMessage.ValidateAndSerialize(message, schemas, 1024L * 1024, cancellationToken);
        return new BookOnixExportResult(onixBytes, publication, ImportDiagnostics, ImportLossAcknowledged);
    }

    private static void RequireOnixHttpUrl(string url, string name) {
        RequireOnixText(url, name);
        if (url.Any(char.IsWhiteSpace) || !Uri.TryCreate(url, UriKind.Absolute, out var parsed) ||
            (parsed.Scheme != Uri.UriSchemeHttps && parsed.Scheme != Uri.UriSchemeHttp) || parsed.UserInfo.Length != 0)
            throw new ArgumentException("Supply an absolute HTTP(S) URL without credentials.", name);
    }

    private static void RequireOnixText(string value, string name) {
        if ((value == null || string.IsNullOrWhiteSpace(value))) throw new ArgumentException("A non-empty value is required.", name);
        if (value.Length > 4096) throw new ArgumentException("ONIX text fields cannot exceed 4096 characters in this profile.", name);
        XmlConvert.VerifyXmlChars(value);
    }
}
