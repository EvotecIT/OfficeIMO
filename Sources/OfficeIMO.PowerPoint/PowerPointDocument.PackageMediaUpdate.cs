using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    internal bool TryUpdatePackageMedia(PowerPointPartRef owner, PowerPointPartRef original, Stream source,
        IReadOnlyList<(OfficeXmlNode Element, string Attribute, string Id)> references) {
        if (EditablePackage is not { } package || original.ContentType is not { } contentType) return false;
        var selected = new HashSet<string>(references.Select(reference => reference.Id), StringComparer.Ordinal);
        PowerPointRelationship[] links = owner.InternalRelationships()
            .Where(link => selected.Contains(link.Id) && link.TargetPart.Equals(original) && IsMediaReferenceType(link.Type))
            .ToArray();
        if (links.Length == 0) throw new InvalidOperationException("The media shape has no replaceable data relationships.");

        // Keep opaque markup and other frames pointing at their original payload. A selected reference uses its own
        // replacement only when the original part would otherwise change another consumer.
        var editedNodes = new HashSet<int>(references.Select(reference => reference.Element.Node));
        bool shared = links.Any(link => PowerPointPartRef.ReferencesRelationship(owner.Root, link.Id, editedNodes)) ||
            IsMediaTargetedElsewhere(package, owner, original, selected);
        if (source.CanSeek) source.Position = 0;
        byte[] bytes = OfficeStreamReader.ReadAllBytes(source);
        if (!shared) {
            package.ReplacePart(original.Name, bytes, bytes.Length);
            MarkPackageEdited();
            return true;
        }

        string suffix = Path.GetExtension(original.Name).TrimStart('.');
        if (suffix.Length == 0) suffix = DefaultReplacementMediaExtension(contentType);
        int sequence = 1;
        const string mediaStem = "/media/mediadata";
        string part = mediaStem + suffix;
        if (package.PartExists(part)) part = NextFreePartName(package, mediaStem, suffix, ref sequence);
        OfficeXmlTree relationships = package.GetRelationships(owner.Name);
        HashSet<string> usedIds = ReadPackageRelationshipIds(relationships);
        var newIds = new Dictionary<string, string>(StringComparer.Ordinal);
        long next = 1;
        package.CreateBinaryPart(part, null, bytes);
        try {
            foreach (PowerPointRelationship link in links) {
                string id = ReserveSlideRelationshipId(usedIds, ref next);
                package.AddRelationship(owner.Name, link.Type, part, id: id);
                newIds.Add(link.Id, id);
            }
        } catch {
            foreach (string id in newIds.Values) relationships.Remove(FindRelationship(relationships, id));
            package.DeletePart(part);
            InvalidatePackageRelationships();
            throw;
        }
        if (suffix.StartsWith(".", StringComparison.Ordinal)) package.AddDefaultContentType(suffix.Substring(1), contentType);
        if (package.GetContentType(part) != contentType) package.SetOverride(part, contentType);
        foreach ((OfficeXmlNode element, string attribute, string id) in references) {
            if (newIds.TryGetValue(id, out string? replacement)) element.SetAttribute(OfficeXmlNamespaces.Relationships, attribute, replacement);
        }
        foreach (PowerPointRelationship link in links) {
            if (!PowerPointPartRef.ReferencesRelationship(owner.Root, link.Id))
                relationships.Remove(FindRelationship(relationships, link.Id));
        }
        InvalidatePackageRelationships();
        MarkPackageEdited();
        return true;
    }

    // A media part with no physical extension is detached using the default for its existing content type.
    private static string DefaultReplacementMediaExtension(string contentType) => contentType switch {
        "audio/aiff" => ".aiff",
        "audio/midi" => ".midi",
        "audio/mp3" => ".mp3",
        "audio/mpeg" or "video/mpeg" => ".mpeg",
        "audio/ogg" or "video/ogg" => ".ogg",
        "audio/wav" => ".wav",
        "audio/x-ms-wma" => ".wma",
        "video/avi" => ".avi",
        "video/mp4" => ".mp4",
        "video/quicktime" => ".mov",
        "video/x-ms-wmv" => ".wmv",
        _ => ".bin"
    };

    private static bool IsMediaReferenceType(string type) =>
        OfficeXmlNamespaces.NormalizeRelationshipType(type) is PowerPointMedia.PlaybackMediaRelationshipType or
            OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio" or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "video";

    private static bool IsMediaTargetedElsewhere(OfficeOpcEditablePackage package, PowerPointPartRef owner,
        PowerPointPartRef media, HashSet<string> localIds) {
        string ownerRelationships = OfficeOpcPartNames.GetRelationshipsPartName(owner.Name);
        string part = PartIdentity(media.Name);
        const int relations = OfficeXmlNamespaces.PackageRelationships;
        foreach (string name in package.PartNames) {
            if (OfficeOpcPartNames.GetRelationshipSourceDirectory(name) == null) continue;
            bool local = OfficeAsciiIgnoreCaseComparer.Instance.Equals(PartIdentity(name), PartIdentity(ownerRelationships));
            OfficeXmlTree tree = package.GetXml(name);
            var root = new OfficeXmlNode(tree, tree.Root);
            foreach (OfficeXmlNode link in root.Children(relations, "Relationship")) {
                if (local && link.Attribute("Id") is { } id && localIds.Contains(id)) continue;
                if (string.Equals(link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                if (OfficeOpcPartNames.ResolveRelationshipTarget(name, link.Attribute("Target")) is { } target &&
                    OfficeAsciiIgnoreCaseComparer.Instance.Equals(PartIdentity(target), part)) return true;
            }
        }
        return false;
    }
}
