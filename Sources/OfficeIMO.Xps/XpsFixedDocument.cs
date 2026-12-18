namespace OfficeIMO.Xps;

/// <summary>An editable native fixed document. Page references retain their attributes and link-target declarations.</summary>
public sealed partial class XpsFixedDocument {
    internal XpsDocument Owner { get; }
    internal XElement Markup { get; set; }
    internal XpsFixedDocument(XpsDocument owner, string partName, XElement markup) { Owner = owner; PartName = partName; Markup = markup; }
    /// <summary>Native package part name, without a leading slash.</summary>
    public string PartName { get; }
    /// <summary>Pages in this fixed document, including repeated references to shared native pages.</summary>
    public IReadOnlyList<XpsPage> Pages => Markup.Elements().Select(e => Owner.ResolvePage(PartName, e)).ToArray();
    /// <summary>Returns a detached copy of native fixed-document markup.</summary>
    public XElement GetMarkup() => new(Markup);
    /// <summary>Adds a new page at the end or at a zero-based index, including when this fixed document was loaded from a package. The size defaults to US Letter.</summary>
    /// <param name="size">Page size; US Letter when null.</param>
    /// <param name="language">Language of the page.</param>
    /// <param name="index">Zero-based position, or <c>null</c> to append the page.</param>
    public XpsPage AddPage(global::OfficeIMO.OfficePageSize? size = null, string language = "en-US", int? index = null) => InsertNewPage(index ?? Markup.Elements().Count(), size, language);
    internal XpsPage InsertNewPage(int index, global::OfficeIMO.OfficePageSize? size, string language, bool attach = false) {
        XpsDocument.CheckIndex(index, Markup.Elements().Count(), true);
        var pageSize = size ?? global::OfficeIMO.OfficePageSizes.Letter;
        double width = pageSize.Width.ToPixels(), height = pageSize.Height.ToPixels();
        XpsPage.ValidatePageDimension(width); XpsPage.ValidatePageDimension(height);
        ArgumentException.ThrowIfNullOrWhiteSpace(language);
        XNamespace ns = XpsPackage.Namespace(Owner.Format);
        string name = Owner.NewPartName(PartName.Substring(0, PartName.LastIndexOf('/') + 1) + "Pages/", ".fpage");
        var page = new XpsPage(Owner, name, new XElement(ns + "FixedPage", new XAttribute("Width", XpsPackage.N(width)), new XAttribute("Height", XpsPackage.N(height)), new XAttribute(XNamespace.Xml + "lang", language)));
        InsertPageCore(index, page, true, attach); return page;
    }
    /// <summary>Adds another reference to a page owned by this package. The page and its relative resource base are shared.</summary>
    /// <param name="page">Page of this package.</param>
    /// <param name="index">Zero-based position, or <c>null</c> to append the reference.</param>
    public XpsPage AddPage(XpsPage page, int? index = null) {
        ArgumentNullException.ThrowIfNull(page);
        if (page.Document != Owner) throw new ArgumentException("The page belongs to another package.", nameof(page));
        int position = index ?? Markup.Elements().Count();
        XpsDocument.CheckIndex(position, Markup.Elements().Count(), true);
        InsertPageCore(position, page, false);
        return page;
    }
    private void InsertPageCore(int index, XpsPage page, bool pending, bool attach = false) {
        var markup = new XElement(Markup);
        var reference = new XElement(markup.Name.Namespace + "PageContent", new XAttribute("Source", "/" + page.PartName), new XAttribute("Width", XpsPackage.N(page.PixelWidth)), new XAttribute("Height", XpsPackage.N(page.PixelHeight)));
        XpsDocument.InsertChild(markup, index, reference); Owner.CommitDocument(this, markup, pending ? page : null, attach);
    }
    /// <summary>Removes one page reference. The page part and associated resources remain in the package.</summary>
    public void RemovePageAt(int index) {
        XpsDocument.CheckIndex(index, Markup.Elements().Count(), false);
        var markup = new XElement(Markup); markup.Elements().ElementAt(index).Remove(); Owner.CommitDocument(this, markup);
    }
    /// <summary>Moves a page reference to its final zero-based index, preserving its native attributes and link targets.</summary>
    public void MovePage(int sourceIndex, int destinationIndex) {
        int count = Markup.Elements().Count(); XpsDocument.CheckIndex(sourceIndex, count, false); XpsDocument.CheckIndex(destinationIndex, count, false);
        var markup = new XElement(Markup); var reference = markup.Elements().ElementAt(sourceIndex); reference.Remove();
        XpsDocument.InsertChild(markup, destinationIndex, reference); Owner.CommitDocument(this, markup);
    }
    /// <summary>Moves one page reference to another fixed document in this package, retaining reference metadata and the page's resource base.</summary>
    /// <remarks>Repeated sequence references to either fixed document observe the change. Use MovePage for moves within one document.</remarks>
    public void MovePageTo(int sourceIndex, XpsFixedDocument destination, int destinationIndex) {
        ArgumentNullException.ThrowIfNull(destination);
        if (destination.Owner != Owner || destination == this) throw new ArgumentException("Choose a different fixed document in this package.", nameof(destination));
        XpsDocument.CheckIndex(sourceIndex, Markup.Elements().Count(), false);
        XpsDocument.CheckIndex(destinationIndex, destination.Markup.Elements().Count(), true);
        var source = new XElement(Markup); var target = new XElement(destination.Markup);
        var reference = source.Elements().ElementAt(sourceIndex);
        // The reference base changes; the native page part and all of its resource bases do not.
        reference.SetAttributeValue("Source", "/" + Owner.ResolvePage(PartName, reference).PartName);
        reference.Remove(); XpsDocument.InsertChild(target, destinationIndex, reference);
        Owner.CommitDocuments(new Dictionary<XpsFixedDocument, XElement> { [this] = source, [destination] = target });
    }

}
