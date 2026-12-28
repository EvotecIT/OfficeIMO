namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Transitional relationship types the engines read and write, spelled once for every format.</summary>
internal static class OfficeOpcRelationshipTypes {
    private const string OfficeDocumentPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private const string PackagePrefix = "http://schemas.openxmlformats.org/package/2006/relationships/";
    private const string Office2006Prefix = "http://schemas.microsoft.com/office/2006/relationships/";
    private const string Office2007Prefix = "http://schemas.microsoft.com/office/2007/relationships/";

    internal const string OfficeDocument = OfficeDocumentPrefix + "officeDocument";
    internal const string Hyperlink = OfficeDocumentPrefix + "hyperlink";
    internal const string Theme = OfficeDocumentPrefix + "theme";
    internal const string ThemeOverride = OfficeDocumentPrefix + "themeOverride";
    internal const string Slide = OfficeDocumentPrefix + "slide";
    internal const string SlideLayout = OfficeDocumentPrefix + "slideLayout";
    internal const string SlideMaster = OfficeDocumentPrefix + "slideMaster";
    internal const string NotesSlide = OfficeDocumentPrefix + "notesSlide";
    internal const string ExtendedProperties = OfficeDocumentPrefix + "extended-properties";
    internal const string CustomProperties = OfficeDocumentPrefix + "custom-properties";
    internal const string Comments = OfficeDocumentPrefix + "comments";
    internal const string Image = OfficeDocumentPrefix + "image";
    internal const string Audio = OfficeDocumentPrefix + "audio";
    internal const string Video = OfficeDocumentPrefix + "video";
    internal const string Chart = OfficeDocumentPrefix + "chart";
    internal const string Package = OfficeDocumentPrefix + "package";
    internal const string OleObject = OfficeDocumentPrefix + "oleObject";
    internal const string CustomXml = OfficeDocumentPrefix + "customXml";
    internal const string CustomXmlProperties = OfficeDocumentPrefix + "customXmlProps";
    internal const string CoreProperties = PackagePrefix + "metadata/core-properties";
    internal const string Thumbnail = PackagePrefix + "metadata/thumbnail";
    internal const string DigitalSignatureOrigin = PackagePrefix + "digital-signature/origin";
    internal const string DigitalSignature = PackagePrefix + "digital-signature/signature";
    internal const string DigitalSignatureCertificate = PackagePrefix + "digital-signature/certificate";
    internal const string VbaProject = Office2006Prefix + "vbaProject";
    internal const string Media = Office2007Prefix + "media";
    internal const string ChartStyle = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
    internal const string ChartColorStyle = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
}

/// <summary>Content types shared by more than one format, spelled once.</summary>
internal static class OfficeOpcContentTypes {
    private const string PresentationMl = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string DigitalSignaturePrefix = "application/vnd.openxmlformats-package.digital-signature-";

    internal const string Relationships = "application/vnd.openxmlformats-package.relationships+xml";
    internal const string CoreProperties = "application/vnd.openxmlformats-package.core-properties+xml";
    internal const string ExtendedProperties = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
    internal const string CustomProperties = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
    internal const string CustomXmlProperties = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";
    internal const string Theme = "application/vnd.openxmlformats-officedocument.theme+xml";
    internal const string ThemeOverride = "application/vnd.openxmlformats-officedocument.themeOverride+xml";
    internal const string Chart = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    internal const string VbaProject = "application/vnd.ms-office.vbaProject";
    internal const string DigitalSignatureOrigin = DigitalSignaturePrefix + "origin";
    internal const string DigitalSignatureXmlSignature = DigitalSignaturePrefix + "xmlsignature+xml";
    internal const string DigitalSignatureCertificate = DigitalSignaturePrefix + "certificate";
    internal const string Slide = PresentationMl + "slide+xml";
    internal const string SlideLayout = PresentationMl + "slideLayout+xml";
    internal const string SlideMaster = PresentationMl + "slideMaster+xml";
    internal const string NotesSlide = PresentationMl + "notesSlide+xml";
    internal const string NotesMaster = PresentationMl + "notesMaster+xml";
}
