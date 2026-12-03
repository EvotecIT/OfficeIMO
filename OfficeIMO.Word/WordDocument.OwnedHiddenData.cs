using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    private const string RelationshipPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
    private const string PeopleRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/people";
    private const string ThumbnailRelationshipType = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";
    private const string Word2012Namespace = "http://schemas.microsoft.com/office/word/2012/wordml";
    private const string DataStoreNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
    private const string CustomPropertiesNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";

    private static string[] CommentPartRelationshipTypes => OwnedCommentParts.RelationshipTypes;

    private static class OwnedCommentParts {
        internal static readonly string[] RelationshipTypes = {
            RelationshipPrefix + "comments",
            "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
            "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
            "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible"
        };
    }

    /// <summary>One relationship of OfficeIMO's own package, reached from the package root.</summary>
    private readonly struct OwnedPackageLink {
        internal OwnedPackageLink(string? owner, string id, string type, string? part, string target, bool external) {
            Owner = owner;
            Id = id;
            Type = type;
            Part = part;
            Target = target;
            External = external;
        }

        internal string? Owner { get; }
        internal string Id { get; }
        internal string Type { get; }
        internal string? Part { get; }
        internal string Target { get; }
        internal bool External { get; }
    }

    private OfficeHiddenDataReport CollectOwnedHiddenData(WordPackageModel model, OfficeHiddenDataOptions? removal) {
        if (removal != null && IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
        var collector = new OfficeHiddenDataCollector("Word", removal);

        CollectWordTrackedChanges(collector);
        CollectOwnedComments(model, collector);
        CollectOwnedHiddenText(model, collector);
        CollectOwnedIdentities(model, collector);
        CollectOwnedDocumentProperties(model, collector);
        CollectOwnedCustomProperties(model, collector);
        CollectOwnedSettings(model, collector);
        CollectOwnedRevisionIdentifiers(model, collector);
        List<OwnedPackageLink> links = OwnedPackageLinks(model.Package);
        CollectOwnedExternalReferences(model, links, collector);
        CollectOwnedCustomXml(model, links, collector);
        CollectOwnedThumbnail(model, links, collector);
        CollectOwnedImagesAndProvenance(model, links, collector);
        CollectOwnedPrinterSettings(model, collector);
        return collector.Build();
    }

    /// <summary>Every relationship in the package, breadth first from the package root; a shared part's links appear once.</summary>
    private static List<OwnedPackageLink> OwnedPackageLinks(OfficeOpcEditablePackage package) {
        var links = new List<OwnedPackageLink>();
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pending = new Queue<string?>();
        pending.Enqueue(null);
        while (pending.Count > 0) {
            string? owner = pending.Dequeue();
            if (!package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(owner))) continue;
            OfficeXmlTree relationships = package.GetRelationships(owner);
            foreach (OfficeXmlNode link in new OfficeXmlNode(relationships, relationships.Root)
                         .Children(OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (link.Attribute("Id") is not { } id) continue;
                string type = OfficeXmlNamespaces.NormalizeRelationshipType(link.Attribute("Type") ?? string.Empty);
                string target = link.Attribute("Target") ?? string.Empty;
                if (string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) {
                    links.Add(new OwnedPackageLink(owner, id, type, null, target, external: true));
                    continue;
                }
                string? part = package.GetRelationshipTarget(owner, id);
                if (part == null || !package.PartExists(part)) continue;
                part = package.GetPartName(part) ?? part;
                links.Add(new OwnedPackageLink(owner, id, type, part, target, external: false));
                if (visited.Add(part)) pending.Enqueue(part);
            }
        }
        return links;
    }

    /// <summary>The story parts in the order the main part relates them, with the labels the report uses.</summary>
    private static List<(string Story, OfficeXmlNode Root)> OwnedHiddenDataStories(WordPackageModel model, bool includeComments) {
        var stories = new List<(string Story, OfficeXmlNode Root)> { ("Document", new OfficeXmlNode(model.Document, model.Document.Root)) };
        AddRelated("header", "Header ", numbered: true);
        AddRelated("footer", "Footer ", numbered: true);
        AddRelated("footnotes", "Footnotes", numbered: false);
        AddRelated("endnotes", "Endnotes", numbered: false);
        if (includeComments) AddRelated("comments", "Comments", numbered: false);
        return stories;

        void AddRelated(string name, string label, bool numbered) {
            int index = 0;
            foreach (string part in WordOwnedSave.RelatedParts(model, RelationshipPrefix + name)) {
                if (!model.Package.PartExists(part)) continue;
                OfficeXmlTree tree = model.Package.GetXml(part);
                if (!tree.IsElement(tree.Root, WordXml.W, RootName(name))) continue;
                stories.Add((numbered ? label + (++index).ToString(CultureInfo.InvariantCulture) : label, new OfficeXmlNode(tree, tree.Root)));
                if (!numbered) break;
            }
        }

        static string RootName(string name) => name switch {
            "header" => "hdr",
            "footer" => "ftr",
            _ => name
        };
    }

    private static List<(string Story, OfficeXmlNode Root)> OwnedDefinitionRoots(WordPackageModel model, bool includeSettings) {
        var roots = new List<(string Story, OfficeXmlNode Root)>();
        if (model.StylesRoot(create: false) is { Exists: true } styles) roots.Add(("Styles", styles));
        if (model.NumberingRoot(create: false) is { Exists: true } numbering) roots.Add(("Numbering", numbering));
        if (includeSettings && model.SettingsRoot(create: false) is { Exists: true } settings) roots.Add(("Settings", settings));
        return roots;
    }

    /// <summary>Runs an edit of an owned part tree and marks the package changed.</summary>
    private static void EditOwnedTree(WordPackageModel model, OfficeXmlNode node, Action edit) {
        if (ReferenceEquals(node.Tree, model.Document)) WordOwnedEdits.PrepareBodyEdit(model);
        edit();
        model.MarkChanged();
    }

    private void CollectOwnedComments(WordPackageModel model, OfficeHiddenDataCollector collector) {
        foreach (WordComment comment in WordComment.GetAllComments(this)) {
            collector.Add(OfficeHiddenDataKind.Comments, "Comment " + comment.Id,
                "Comment by " + (comment.Author ?? "unknown author"), comment.Text, comment.Remove);
        }
        if (!collector.Removes(OfficeHiddenDataKind.Comments)) return;

        string? commentsPart = WordOwnedSave.RelatedParts(model, CommentPartRelationshipTypes[0]).FirstOrDefault();
        if (commentsPart != null && model.Package.PartExists(commentsPart)) {
            OfficeXmlTree tree = model.Package.GetXml(commentsPart);
            foreach (OfficeXmlNode _ in new OfficeXmlNode(tree, tree.Root).Children()) return;
        }
        var types = new HashSet<string>(CommentPartRelationshipTypes, StringComparer.Ordinal);
        if (WordPartView.RemoveOwnedPartRelationships(model.Package, model.MainPartName,
                link => types.Contains(OfficeXmlNamespaces.NormalizeRelationshipType(link.Attribute("Type") ?? string.Empty)))) {
            model.MarkChanged();
        }
    }

    private void CollectOwnedHiddenText(WordPackageModel model, OfficeHiddenDataCollector collector) {
        var resolver = new WordStyleResolver(GetStyleDefinitionsRoot());
        const int W = WordXml.W;
        foreach ((string story, OfficeXmlNode root) in OwnedHiddenDataStories(model, includeComments: false)) {
            int paragraphIndex = 0;
            foreach (OfficeXmlNode paragraph in root.DescendantElements().Where(node => node.Is(W, "p")).ToList()) {
                paragraphIndex++;
                var hidden = new List<OfficeXmlNode>();
                foreach (OfficeXmlNode run in paragraph.Children(W, "r")) {
                    if (run.DescendantElements().Any(node => node.Is(W, "fldChar") || node.Is(W, "instrText"))) continue;
                    if (resolver.Resolve(run).Vanish) hidden.Add(run);
                }
                if (hidden.Count == 0) continue;
                var text = new System.Text.StringBuilder();
                foreach (OfficeXmlNode run in hidden) {
                    foreach (OfficeXmlNode item in run.Children(W, "t")) text.Append(item.InnerText);
                }
                collector.Add(OfficeHiddenDataKind.HiddenContent,
                    story + " paragraph " + paragraphIndex.ToString(CultureInfo.InvariantCulture), "Hidden text", text.ToString(),
                    () => EditOwnedTree(model, root, () => hidden.ForEach(run => run.Remove())));
            }
        }
    }

    private static void CollectOwnedIdentities(WordPackageModel model, OfficeHiddenDataCollector collector) {
        string? people = WordOwnedSave.RelatedParts(model, PeopleRelationshipType).FirstOrDefault();
        if (people != null && model.Package.PartExists(people)) {
            OfficeXmlTree tree = model.Package.GetXml(people);
            var names = new List<string>();
            foreach (OfficeXmlNode person in new OfficeXmlNode(tree, tree.Root).Children()) {
                if (person.NamespaceUri != Word2012Namespace || person.LocalName != "person") continue;
                if (AttributeValue(person, Word2012Namespace, "author") is { Length: > 0 } name) names.Add(name);
            }
            collector.Add(OfficeHiddenDataKind.PersonalIdentities, model.Package.GetPartName(people) ?? people,
                "People part with reviewer identities", string.Join(", ", names), () => {
                    WordPartView.RemoveOwnedPartRelationships(model.Package, model.MainPartName,
                        link => OfficeXmlNamespaces.NormalizeRelationshipType(link.Attribute("Type") ?? string.Empty) == PeopleRelationshipType);
                    model.MarkChanged();
                });
        }

        var roots = OwnedHiddenDataStories(model, includeComments: true);
        roots.AddRange(OwnedDefinitionRoots(model, includeSettings: false));
        var byAuthor = new Dictionary<string, List<(string Story, OfficeXmlNode Element)>>(StringComparer.Ordinal);
        foreach ((string story, OfficeXmlNode root) in roots) {
            foreach (OfficeXmlNode element in root.DescendantElements()) {
                string? author = element.Attribute(WordXml.W, "author");
                if (author == null) continue;
                if (!byAuthor.TryGetValue(author, out var elements)) byAuthor[author] = elements = new();
                elements.Add((story, element));
            }
        }

        foreach (KeyValuePair<string, List<(string Story, OfficeXmlNode Element)>> group in byAuthor) {
            string anonymous = collector.Removal?.AnonymousAuthor ?? string.Empty;
            if (collector.Removal != null && group.Key == anonymous) continue;
            string locations = string.Join(", ", group.Value.Select(item => item.Story).Distinct());
            collector.Add(OfficeHiddenDataKind.PersonalIdentities, locations,
                "Author name on " + group.Value.Count.ToString(CultureInfo.InvariantCulture) + " comment or revision marks", group.Key,
                () => {
                    string initials = collector.Removal!.AnonymousInitials;
                    foreach ((_, OfficeXmlNode element) in group.Value) {
                        EditOwnedTree(model, element, () => {
                            element.SetAttribute(WordXml.W, "author", anonymous);
                            if (element.Attribute(WordXml.W, "initials") != null) element.SetAttribute(WordXml.W, "initials", initials);
                        });
                    }
                }, removedOutcome: OfficeHiddenDataOutcome.Anonymized);
        }
    }

    private void CollectOwnedDocumentProperties(WordPackageModel model, OfficeHiddenDataCollector collector) {
        const OfficeHiddenDataKind kind = OfficeHiddenDataKind.DocumentProperties;
        const string core = "/docProps/core.xml";
        WordBuiltinDocumentProperties properties = Properties;
        if (!string.IsNullOrEmpty(properties.Creator)) collector.Add(kind, core, "Author", properties.Creator, () => properties.Creator = null);
        if (!string.IsNullOrEmpty(properties.LastModifiedBy)) collector.Add(kind, core, "Last modified by", properties.LastModifiedBy, () => properties.LastModifiedBy = null);
        if (properties.LastPrinted is DateTime printed) collector.Add(kind, core, "Last printed", printed.ToString("u", CultureInfo.InvariantCulture), () => properties.LastPrinted = null);
        if (!string.IsNullOrEmpty(properties.Revision)) collector.Add(kind, core, "Revision number", properties.Revision, () => properties.Revision = null);

        OfficeXmlNode root = model.ApplicationPropertiesRoot(create: false);
        if (root.IsNone) return;
        const int ep = OfficeXmlNamespaces.ExtendedProperties;
        AddExtended("Company", "Company");
        AddExtended("Manager", "Manager");
        AddExtended("Template", "Template");
        if (root.Child(ep, "TotalTime") is var total && (total.IsNone || total.InnerText != "0")) AddExtended("TotalTime", "Total editing time (minutes)");
        AddExtended("HyperlinkBase", "Hyperlink base");

        void AddExtended(string name, string description) {
            OfficeXmlNode node = root.Child(ep, name);
            if (node.IsNone || string.IsNullOrEmpty(node.InnerText)) return;
            collector.Add(kind, "/docProps/app.xml", description, node.InnerText, () => {
                node.Remove();
                model.MarkChanged();
            });
        }
    }

    private void CollectOwnedCustomProperties(WordPackageModel model, OfficeHiddenDataCollector collector) {
        OfficeXmlNode root = model.CustomPropertiesRoot(create: false);
        if (root.IsNone) return;
        foreach (OfficeXmlNode property in root.Children().ToList()) {
            if (property.NamespaceUri != CustomPropertiesNamespace || property.LocalName != "property") continue;
            string name = property.Attribute("name") ?? string.Empty;
            collector.Add(OfficeHiddenDataKind.CustomProperties, "/docProps/custom.xml", "Custom property '" + name + "'",
                property.InnerText, () => {
                    property.Remove();
                    CustomProperties.Remove(name);
                    model.MarkChanged();
                });
        }

        if (!collector.Removes(OfficeHiddenDataKind.CustomProperties)) return;
        foreach (OfficeXmlNode child in root.Children()) {
            if (child.NamespaceUri == CustomPropertiesNamespace && child.LocalName == "property") return;
        }
        const string relationship = RelationshipPrefix + "custom-properties";
        if (WordPartView.RemoveOwnedPartRelationships(model.Package, null,
                link => OfficeXmlNamespaces.NormalizeRelationshipType(link.Attribute("Type") ?? string.Empty) == relationship)) {
            model.MarkChanged();
        }
    }

    private void CollectOwnedSettings(WordPackageModel model, OfficeHiddenDataCollector collector) {
        OfficeXmlNode settings = model.SettingsRoot(create: false);
        if (settings.IsNone || settings.Tree is not { } tree || model.Package.FindPartName(tree) is not { } settingsPart) return;
        string location = model.Package.GetPartName(settingsPart) ?? settingsPart;
        const int W = WordXml.W;

        OfficeXmlNode variables = settings.Child(W, "docVars");
        foreach (OfficeXmlNode variable in variables.Children(W, "docVar").ToList()) {
            string name = variable.Attribute(W, "name") ?? string.Empty;
            collector.Add(OfficeHiddenDataKind.DocumentVariables, location, "Document variable '" + name + "'", variable.Attribute(W, "val"), () => {
                variable.Remove();
                DocumentVariables.Remove(name);
                model.MarkChanged();
            });
        }
        if (variables.Exists && collector.Removes(OfficeHiddenDataKind.DocumentVariables) && !HasChildElement(variables)) {
            variables.Remove();
            model.MarkChanged();
        }

        OfficeXmlNode template = settings.Child(W, "attachedTemplate");
        if (template.IsNone) return;
        string? templateId = template.Attribute(OfficeXmlNamespaces.Relationships, "id");
        string? path = null;
        if (templateId != null) {
            foreach (OwnedPackageLink link in OwnedPackageLinks(model.Package)) {
                if (link.External && link.Owner == settingsPart && link.Id == templateId) { path = link.Target; break; }
            }
        }
        collector.Add(OfficeHiddenDataKind.ExternalReferences, location, "Attached template", path, () => {
            template.Remove();
            if (templateId != null) {
                WordPartView.RemoveOwnedPartRelationships(model.Package, settingsPart, link => link.Attribute("Id") == templateId &&
                    string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase));
            }
            model.MarkChanged();
        });
    }

    private static void CollectOwnedRevisionIdentifiers(WordPackageModel model, OfficeHiddenDataCollector collector) {
        var roots = OwnedHiddenDataStories(model, includeComments: true);
        roots.AddRange(OwnedDefinitionRoots(model, includeSettings: true));
        const int W = WordXml.W;
        foreach ((string story, OfficeXmlNode root) in roots) {
            var attributes = new List<(OfficeXmlNode Element, string LocalName)>();
            var elements = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode element in root.DescendantElements()) {
                if (element.Parent.Is(W, "rsids")) continue;
                if (element.Is(W, "rsids") || element.Is(W, "rsid")) {
                    elements.Add(element);
                    continue;
                }
                foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                    if (attribute.NamespaceUri == WordprocessingNamespace && attribute.LocalName.StartsWith("rsid", StringComparison.Ordinal)) {
                        attributes.Add((element, attribute.LocalName));
                    }
                }
            }
            if (attributes.Count == 0 && elements.Count == 0) continue;
            collector.Add(OfficeHiddenDataKind.RevisionIdentifiers, story,
                (attributes.Count + elements.Count).ToString(CultureInfo.InvariantCulture) + " revision save identifiers", null,
                () => EditOwnedTree(model, root, () => {
                    foreach ((OfficeXmlNode element, string localName) in attributes) element.RemoveAttribute(W, localName);
                    foreach (OfficeXmlNode element in elements) element.Remove();
                    model.RevisionIdentifiersRemoved = true;
                }));
        }
    }

    private static void CollectOwnedExternalReferences(WordPackageModel model, List<OwnedPackageLink> links, OfficeHiddenDataCollector collector) {
        string? settingsPart = model.SettingsRoot(create: false) is { Tree: { } tree } ? model.Package.FindPartName(tree) : null;
        string? templateId = model.SettingsRoot(create: false).Child(WordXml.W, "attachedTemplate").Attribute(OfficeXmlNamespaces.Relationships, "id");
        var seenOwners = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var ordered = new List<string>();
        foreach (OwnedPackageLink link in links) {
            if (link.Part != null && seenOwners.Add(link.Part)) ordered.Add(link.Part);
        }
        foreach (string part in ordered) {
            foreach (OwnedPackageLink link in links) {
                if (!link.External || !string.Equals(link.Owner, part, StringComparison.OrdinalIgnoreCase)) continue;
                if (link.Type == HyperlinkRelationshipType) continue;
                if (settingsPart != null && string.Equals(part, settingsPart, StringComparison.OrdinalIgnoreCase) && link.Id == templateId) continue;
                collector.Add(OfficeHiddenDataKind.ExternalReferences, part,
                    "Linked external content (" + link.Type.Substring(link.Type.LastIndexOf('/') + 1) + ")",
                    link.Target, null, "Removing linked content would remove it from the document.");
            }
        }
    }

    private void CollectOwnedCustomXml(WordPackageModel model, List<OwnedPackageLink> links, OfficeHiddenDataCollector collector) {
        const string customXml = RelationshipPrefix + "customXml";
        foreach (OwnedPackageLink link in links.ToList()) {
            if (link.External || link.Type != customXml || link.Part is not { } part ||
                !string.Equals(link.Owner, model.MainPartName, StringComparison.OrdinalIgnoreCase)) continue;
            string? reason = OwnedCustomXmlRetainedReason(model, part);
            collector.Add(OfficeHiddenDataKind.CustomXml, part, "Custom XML data part", ReadOwnedRootNamespace(model, part),
                reason == null ? () => {
                    WordPartView.RemoveOwnedPartRelationships(model.Package, model.MainPartName, candidate => candidate.Attribute("Id") == link.Id);
                    model.MarkChanged();
                } : null, reason);
        }
    }

    private string? OwnedCustomXmlRetainedReason(WordPackageModel model, string part) {
        if (ReadOwnedRootNamespace(model, part) == BibliographyNamespace) return "Holds the bibliography sources that citations use.";
        string? properties = WordOwnedSave.RelatedParts(model, part, new[] { RelationshipPrefix + "customXmlProps" }).FirstOrDefault();
        if (properties == null || !model.Package.PartExists(properties)) return null;
        OfficeXmlTree tree = model.Package.GetXml(properties);
        OfficeXmlNode item = new(tree, tree.Root);
        if (item.NamespaceUri != DataStoreNamespace || item.LocalName != "datastoreItem") return null;
        string? itemId = AttributeValue(item, DataStoreNamespace, "itemID");
        if (itemId == null) return null;
        foreach ((_, OfficeXmlNode root) in OwnedHiddenDataStories(model, includeComments: true)) {
            foreach (OfficeXmlNode binding in root.DescendantElements()) {
                if (binding.Is(WordXml.W, "dataBinding") &&
                    string.Equals(binding.Attribute(WordXml.W, "storeItemID"), itemId, StringComparison.OrdinalIgnoreCase)) {
                    return "Content controls are bound to this data.";
                }
            }
        }
        return null;
    }

    private static string? ReadOwnedRootNamespace(WordPackageModel model, string part) {
        try {
            using Stream stream = model.Package.OpenPartRead(part);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            return reader.MoveToContent() == XmlNodeType.Element && reader.NamespaceURI.Length > 0 ? reader.NamespaceURI : null;
        } catch (XmlException) {
            return null;
        }
    }

    private static void CollectOwnedThumbnail(WordPackageModel model, List<OwnedPackageLink> links, OfficeHiddenDataCollector collector) {
        foreach (OwnedPackageLink link in links) {
            if (link.Owner != null || link.External || link.Type != ThumbnailRelationshipType || link.Part is not { } part) continue;
            collector.Add(OfficeHiddenDataKind.Thumbnail, part, "Document thumbnail image", null, () => {
                WordPartView.RemoveOwnedPartRelationships(model.Package, null, candidate => candidate.Attribute("Id") == link.Id);
                model.MarkChanged();
            });
            return;
        }
    }

    private static void CollectOwnedImagesAndProvenance(WordPackageModel model, List<OwnedPackageLink> links, OfficeHiddenDataCollector collector) {
        OfficeOpcEditablePackage package = model.Package;
        string manifest = "/" + OfficeHiddenDataAssets.PackageManifestPath;
        if (package.PartExists(manifest)) {
            byte[] payload;
            using (Stream content = package.OpenPartRead(manifest)) payload = OfficeHiddenDataAssets.ReadAll(content);
            if (OfficeHiddenDataAssets.ProcessPackageManifest(payload, manifest, collector)) {
                string identity = OfficeOpcPackage.GetPartIdentity(manifest);
                WordPartView.RemoveOwnedPartRelationships(package, null, link =>
                    !string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase) &&
                    link.Attribute("Id") is { } id && package.GetRelationshipTarget(null, id) is { } target &&
                    OfficeOpcPackage.GetPartIdentity(target) == identity);
                if (package.PartExists(manifest)) package.DeletePart(manifest);
                model.MarkChanged();
            }
        }

        var related = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var processed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (OwnedPackageLink link in links) {
            if (link.Part is not { } part) continue;
            related.Add(part);
            if (link.Type == WordPackageView.ImageRelationshipType && package.PartExists(part) && processed.Add(part)) ProcessImage(part, unused: false);
        }
        foreach (string part in package.PartNames.ToArray()) {
            if (related.Contains(part) || package.GetContentType(part)?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) != true) continue;
            ProcessImage(part, unused: true);
        }

        void ProcessImage(string part, bool unused) {
            byte[] original;
            using (Stream content = package.OpenPartRead(part)) original = OfficeHiddenDataAssets.ReadAll(content);
            if (OfficeHiddenDataAssets.ProcessImage(original, part, collector, unused) is { } replacement) {
                package.ReplacePart(part, replacement, replacement.Length);
                model.MarkChanged();
            }
        }
    }

    private static void CollectOwnedPrinterSettings(WordPackageModel model, OfficeHiddenDataCollector collector) {
        foreach (OwnedPackageLink link in OwnedPackageLinks(model.Package)) {
            if (link.External || link.Part is not { } part ||
                model.Package.GetContentType(part)?.EndsWith(".printerSettings", StringComparison.OrdinalIgnoreCase) != true) continue;
            collector.Add(OfficeHiddenDataKind.PrinterSettings, part, "Printer settings", null, () => {
                if (link.Owner is { } owner && IsXmlPart(model.Package.GetContentType(owner))) {
                    OfficeXmlTree tree = model.Package.GetXml(owner);
                    OfficeXmlNode root = new(tree, tree.Root);
                    EditOwnedTree(model, root, () => {
                        foreach (OfficeXmlNode element in root.DescendantElements().ToList()) {
                            foreach (OfficeXmlAttribute attribute in element.Attributes().ToList()) {
                                if (attribute.NamespaceUri != PayloadRelationshipNamespace || attribute.Value != link.Id) continue;
                                if (element.LocalName == "printerSettings") element.Remove();
                                else element.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
                                break;
                            }
                        }
                    });
                }
                WordPartView.RemoveOwnedPartRelationships(model.Package, link.Owner, candidate => candidate.Attribute("Id") == link.Id);
                model.MarkChanged();
            });
        }
    }

    private static string? AttributeValue(OfficeXmlNode element, string namespaceUri, string localName) {
        foreach (OfficeXmlAttribute attribute in element.Attributes()) {
            if (attribute.LocalName == localName && attribute.NamespaceUri == namespaceUri) return attribute.Value;
        }
        return null;
    }
}
