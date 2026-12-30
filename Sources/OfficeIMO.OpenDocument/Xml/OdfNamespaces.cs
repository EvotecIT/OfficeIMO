namespace OfficeIMO.OpenDocument;

internal static class OdfNamespaces {
    internal static readonly XNamespace Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    internal static readonly XNamespace Text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
    internal static readonly XNamespace Table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    internal static readonly XNamespace Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    /// <summary>Custom-shape details LibreOffice and OpenOffice write next to the standard ones.</summary>
    internal static readonly XNamespace DrawOoo = "http://openoffice.org/2010/draw";
    internal static readonly XNamespace Chart = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
    internal static readonly XNamespace Presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";
    internal static readonly XNamespace Style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
    internal static readonly XNamespace Number = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
    internal static readonly XNamespace Fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
    internal static readonly XNamespace Svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    internal static readonly XNamespace XLink = "http://www.w3.org/1999/xlink";
    internal static readonly XNamespace Meta = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
    internal static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
    internal static readonly XNamespace Manifest = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
    internal static readonly XNamespace Config = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
    internal static readonly XNamespace Of = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";
    internal static readonly XNamespace Anim = "urn:oasis:names:tc:opendocument:xmlns:animation:1.0";
    internal static readonly XNamespace Smil = "urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0";
    internal static readonly XNamespace Script = "urn:oasis:names:tc:opendocument:xmlns:script:1.0";
    internal static readonly XNamespace Form = "urn:oasis:names:tc:opendocument:xmlns:form:1.0";
    /// <summary>Word form fields that LibreOffice keeps in the text.</summary>
    internal static readonly XNamespace Field = "urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0";
    internal static readonly XNamespace CalcExt = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
    internal static readonly XNamespace LoExt = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
}
