namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Transitional relationship types the engines read and write, spelled once for every format.</summary>
internal static class OfficeOpcRelationshipTypes {
    private const string OfficeDocumentPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private const string PackagePrefix = "http://schemas.openxmlformats.org/package/2006/relationships/";

    internal const string OfficeDocument = OfficeDocumentPrefix + "officeDocument";
    internal const string Hyperlink = OfficeDocumentPrefix + "hyperlink";
    internal const string Theme = OfficeDocumentPrefix + "theme";
    internal const string ThemeOverride = OfficeDocumentPrefix + "themeOverride";
    internal const string Slide = OfficeDocumentPrefix + "slide";
    internal const string SlideLayout = OfficeDocumentPrefix + "slideLayout";
    internal const string SlideMaster = OfficeDocumentPrefix + "slideMaster";
    internal const string NotesSlide = OfficeDocumentPrefix + "notesSlide";
    internal const string CoreProperties = PackagePrefix + "metadata/core-properties";
    internal const string Thumbnail = PackagePrefix + "metadata/thumbnail";
    internal const string DigitalSignatureOrigin = PackagePrefix + "digital-signature/origin";
    internal const string DigitalSignature = PackagePrefix + "digital-signature/signature";
}

/// <summary>Content types shared by more than one format, spelled once.</summary>
internal static class OfficeOpcContentTypes {
    private const string PresentationMl = "application/vnd.openxmlformats-officedocument.presentationml.";

    internal const string Relationships = "application/vnd.openxmlformats-package.relationships+xml";
    internal const string CoreProperties = "application/vnd.openxmlformats-package.core-properties+xml";
    internal const string ExtendedProperties = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
    internal const string Theme = "application/vnd.openxmlformats-officedocument.theme+xml";
    internal const string ThemeOverride = "application/vnd.openxmlformats-officedocument.themeOverride+xml";
    internal const string Slide = PresentationMl + "slide+xml";
    internal const string SlideLayout = PresentationMl + "slideLayout+xml";
    internal const string SlideMaster = PresentationMl + "slideMaster+xml";
    internal const string NotesSlide = PresentationMl + "notesSlide+xml";
    internal const string NotesMaster = PresentationMl + "notesMaster+xml";
}
