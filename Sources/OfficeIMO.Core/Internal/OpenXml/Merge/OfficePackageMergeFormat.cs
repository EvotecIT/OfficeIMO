using System.Xml.Linq;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>What a document format knows about its own markup when two sets of changes are combined.</summary>
internal abstract class OfficePackageMergeFormat {
    /// <summary>Pairs the parts that are merged piece by piece and gives both versions the ancestor's identifiers.</summary>
    internal abstract void Prepare(OfficePackageMerge merge);

    /// <summary>Removes what a program writes on its own, such as the last cursor position, from markup just read.</summary>
    internal virtual void Normalize(OfficeMergeVersion version, string part, XElement root) { }

    /// <summary>Whether the children of an element are merged one by one. Other elements are taken whole.</summary>
    internal abstract bool IsContainer(XElement element);

    /// <summary>The identity of an element among its siblings, or null when only its content tells it apart.</summary>
    internal abstract string? IdentityOf(XElement element);

    /// <summary>The place of a child whose order the format prescribes, or null when the order is the author's.</summary>
    internal virtual long? OrderOf(XElement parent, XElement child) => null;

    /// <summary>Whether two additions at the same place can both be kept without asking, such as two shapes on a slide.</summary>
    internal virtual bool KeepsBothAdditions(XElement parent) => false;

    internal virtual bool IsIgnored(XElement element) => false;
    internal virtual bool IsIgnored(XAttribute attribute) => false;
    internal virtual bool IsIgnoredRelationship(string type) => false;

    /// <summary>The fingerprint of an element whose markup can be written in several ways, or null to read it as written.</summary>
    internal virtual OfficeMergeHash? ReplaceMeaning(OfficeMergeVersion version, string part, XElement element) => null;

    /// <summary>What an attribute stands for when its value is an index into another part, or null for the value itself.</summary>
    internal virtual string? MeaningOf(OfficeMergeVersion version, string part, XAttribute attribute) => null;

    /// <summary>Changes the indexes in markup copied from the incoming version to those of the receiving one.</summary>
    internal virtual void Import(OfficePackageMerge merge, string incomingPart, XElement copy) { }

    /// <summary>
    /// Merges an element whose facets are independent, such as the value and the format of a cell. Null leaves it to the
    /// general rules; false reports a conflict. An element only the two versions added has no ancestor.
    /// </summary>
    internal virtual bool? MergeFacets(OfficePackageMerge merge, (string Ancestor, string Local, string Incoming) parts, XElement? ancestor, XElement local,
        XElement incoming, Func<XElement> import) => null;

    internal virtual void Finish(OfficePackageMerge merge) { }

    /// <summary>Looks for references the result would break, in the parts it still has.</summary>
    internal virtual void Verify(OfficePackageMerge merge, IReadOnlyCollection<string> parts) { }

    internal abstract string Describe(OfficeMergeVersion version, string part, XElement element);
    internal abstract string? TextOf(OfficeMergeVersion version, XElement element);
}
