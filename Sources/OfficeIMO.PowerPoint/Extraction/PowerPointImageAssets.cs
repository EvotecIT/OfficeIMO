using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

internal static class PowerPointImageAssets {
    private const int Presentation = OfficeXmlNamespaces.PresentationML;
    private const int Drawing = OfficeXmlNamespaces.DrawingML;
    private const int Relationships = OfficeXmlNamespaces.Relationships;
    private const string ImageRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image";

    internal static IEnumerable<(PowerPointPartRef Owner, string Id, PowerPointPartRef Image)> Enumerate(
        PowerPointPartRef slide, bool includeNotes, CancellationToken cancellationToken) {
        var visited = new HashSet<PowerPointPartRef>();
        var pending = new Stack<(PowerPointPartRef Owner, string? Id, string? Type, PowerPointPartRef Part)>();
        pending.Push((default, null, null, slide));
        while (pending.Count != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var (owner, id, type, part) = pending.Pop();
            if (id != null && type != null && OfficeXmlNamespaces.NormalizeRelationshipType(type) == ImageRelationship) {
                yield return (owner, id, part);
            } else if ((includeNotes || part.Kind != PowerPointPartKind.NotesSlide) && visited.Add(part)) {
                foreach (PowerPointRelationship relationship in part.InternalRelationships().Reverse()) {
                    pending.Push((part, relationship.Id, relationship.Type, relationship.TargetPart));
                }
            }
        }
    }

    /// <summary>Finds where a part shows its images, by relationship, with the source rectangle that crops each one there.
    /// One pass over the part serves all its images.</summary>
    internal static Dictionary<string, List<(string? Alt, string? Title, bool Hidden, OfficeXmlNode Crop)>> Placements(PowerPointPartRef owner) {
        var placements = new Dictionary<string, List<(string? Alt, string? Title, bool Hidden, OfficeXmlNode Crop)>>(StringComparer.Ordinal);
        foreach (OfficeXmlNode blip in ImageBlips(owner.Root)) {
            string? embedded = blip.Attribute(Relationships, "embed"), linked = blip.Attribute(Relationships, "link");
            if (embedded == null && linked == null) continue;
            OfficeXmlNode properties = default;
            bool hidden = false;
            for (OfficeXmlNode ancestor = blip.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if (ancestor.NamespaceId != Presentation) continue;
                string? container = ancestor.LocalName switch {
                    "sp" => "nvSpPr",
                    "cxnSp" => "nvCxnSpPr",
                    "pic" => "nvPicPr",
                    "graphicFrame" => "nvGraphicFramePr",
                    "grpSp" => "nvGrpSpPr",
                    _ => null
                };
                if (container == null) continue;
                OfficeXmlNode drawing = ancestor.Child(Presentation, container).Child(Presentation, "cNvPr");
                if (properties.IsNone) properties = drawing;
                hidden |= drawing.BooleanAttribute("hidden") == true;
            }
            var placement = (Normalize(properties.Attribute("descr")), Normalize(properties.Attribute("title")), hidden, blip.Parent.Child(Drawing, "srcRect"));
            Add(embedded, placement);
            if (linked != embedded) Add(linked, placement);
        }
        return placements;

        void Add(string? id, (string? Alt, string? Title, bool Hidden, OfficeXmlNode Crop) placement) {
            if (id == null) return;
            if (!placements.TryGetValue(id, out var instances)) placements.Add(id, instances = new());
            instances.Add(placement);
        }
    }

    private static IEnumerable<OfficeXmlNode> ImageBlips(OfficeXmlNode root) {
        var pending = new Stack<OfficeXmlNode>();
        PushChildren(root);
        while (pending.Count > 0) {
            OfficeXmlNode node = pending.Pop();
            if (node.LocalName == "extLst") continue;
            if (node.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                PushChildren(PowerPointMarkupCompatibility.SelectBranch(node, OfficeOpenXmlFileFormatVersion.Microsoft365));
                continue;
            }
            if (node.Is(Drawing, "blip")) yield return node;
            PushChildren(node);
        }

        void PushChildren(OfficeXmlNode parent) {
            for (OfficeXmlNode child = parent.LastChild; child.Exists; child = child.PreviousSibling) pending.Push(child);
        }
    }

    private static string? Normalize(string? value) => string.IsNullOrWhiteSpace(value) ? null : value;
}
