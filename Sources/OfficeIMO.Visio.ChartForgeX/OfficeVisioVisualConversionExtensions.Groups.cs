using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

public static partial class OfficeVisioVisualConversionExtensions {
    private static Dictionary<string, string> FindRepresentativeGroupMembers(VisualArtifactInterchangeEnvelope envelope) {
        var parents = envelope.Groups.ToDictionary(group => group.Id, group => group.Topology!.ParentGroupId, StringComparer.Ordinal);
        var members = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var node in envelope.Nodes) {
            for (string? groupId = node.GroupId; groupId is { Length: > 0 } && !members.ContainsKey(groupId); groupId = parents[groupId]) {
                members.Add(groupId, node.Id);
            }
        }
        return members;
    }

    private static void ApplyNativeShapeGroups(
        VisioPage page,
        VisualArtifactInterchangeEnvelope envelope,
        IReadOnlyList<VisioGraphClusterRecord> records,
        OfficeVisioVisualConversionReport report) {
        if (records.Count == 0) return;

        VisioShape[] topLevel = page.Shapes.ToArray();
        var shapes = topLevel.ToDictionary(shape => shape.Id, StringComparer.Ordinal);
        var byId = records.ToDictionary(record => record.Id, StringComparer.Ordinal);
        var groups = new Dictionary<string, NativeShapeGroup>(StringComparer.Ordinal);
        var reservedIds = new HashSet<string>(shapes.Keys, StringComparer.OrdinalIgnoreCase);
        foreach (var connector in page.Connectors) reservedIds.Add(connector.Id);
        for (int index = 0; index < topLevel.Length; index++) {
            VisioShape shell = topLevel[index];
            if (!byId.TryGetValue(shell.Id, out var record)) continue;
            // Each graph shell is followed immediately by its generated caption, before other graph nodes.
            VisioShape? caption = null;
            if (!string.IsNullOrWhiteSpace(record.Text) && index + 1 < topLevel.Length) {
                VisioShape candidate = topLevel[index + 1];
                if (candidate.MasterNameU == "Text Box" && candidate.Text == record.Text) caption = candidate;
            }
            groups.Add(shell.Id, new NativeShapeGroup(shell, caption,
                shell.PinX.ToInches() - shell.Width.ToInches() / 2D,
                shell.PinY.ToInches() - shell.Height.ToInches() / 2D));
        }

        foreach (var source in envelope.Groups) {
            if (source.Topology!.ParentGroupId is not { } parentId || !groups.TryGetValue(source.Id, out var child)) continue;
            if (groups.TryGetValue(parentId, out var parent)) {
                ReparentPreparedShape(page, child.Shell, parent);
            } else {
                report.Warn(OfficeVisioVisualDiagnosticCode.GroupNotProjected, OfficeVisioVisualEntityKind.Group, source.Id, "nativeShapeGroupParent",
                    $"Group '{source.Id}' remains outside its unavailable parent group '{parentId}'.");
            }
        }

        foreach (var node in envelope.Nodes) {
            if (node.GroupId != null && groups.TryGetValue(node.GroupId, out var group)) {
                ReparentPreparedShape(page, shapes[node.Id.Trim()], group);
            }
        }

        foreach (var source in envelope.Groups) {
            if (!groups.TryGetValue(source.Id, out var group)) continue;
            if (group.Shell.Children.Count == 0) {
                report.Warn(OfficeVisioVisualDiagnosticCode.GroupNotProjected, OfficeVisioVisualEntityKind.Group, source.Id, "nativeShapeGroupMembership",
                    $"Group '{source.Id}' has no projected members and remains a background zone.");
                continue;
            }
            if (group.Caption != null) ReparentPreparedShape(page, group.Caption, group, childIndex: 0);
            AddNativeGroupSurface(group.Shell, source, reservedIds, report);
        }
    }

    private static void ReparentPreparedShape(VisioPage page, VisioShape child, NativeShapeGroup parent, int childIndex = -1) {
        // Prepared graph shells have no rotation and use centered local pins; their captured origins are in page space.
        double x = child.PinX.ToInches() - parent.Left;
        double y = child.PinY.ToInches() - parent.Bottom;
        page.ReparentShape(child, parent.Shell, childIndex);
        child.PinX = OfficeLength.Inches(x);
        child.PinY = OfficeLength.Inches(y);
    }

    private static void AddNativeGroupSurface(VisioShape shell, VisualArtifactInterchangeGroup source,
        HashSet<string> reservedIds, OfficeVisioVisualConversionReport report) {
        var (fill, fillPattern) = NativeGroupPaint(source.BackgroundColor, shell.FillColor, shell.FillPattern, "background", source.Id, report);
        var (line, linePattern) = NativeGroupPaint(source.BorderColor, shell.LineColor, shell.LinePattern, "border", source.Id, report);
        if (fillPattern == 0 && linePattern == 0) return;

        string baselineId = source.Id + "-surface";
        string surfaceId = baselineId;
        for (int suffix = 2; !reservedIds.Add(surfaceId); suffix++) surfaceId = baselineId + "-" + suffix;
        var surface = new VisioShape(surfaceId, OfficeLength.Inches(shell.Width.ToInches() / 2D),
            OfficeLength.Inches(shell.Height.ToInches() / 2D), shell.Width, shell.Height, string.Empty) {
            NameU = "Rectangle",
            FillColor = fill,
            FillPattern = fillPattern,
            LineColor = line,
            LinePattern = linePattern,
            LineWeight = shell.LineWeight
        };
        // The group owns identity and metadata; its first child paints the original background rectangle.
        shell.ChildList.Insert(0, surface);
    }

    private static (OfficeColor Color, int Pattern) NativeGroupPaint(string? authored, OfficeColor fallback, int pattern,
        string feature, string groupId, OfficeVisioVisualConversionReport report) {
        if (authored != null && (string.Equals(authored, "none", StringComparison.OrdinalIgnoreCase) ||
            OfficeColor.TryParse(authored, OfficeColorSyntax.Css, out OfficeColor color) && color.A == 0)) {
            return (OfficeColor.Transparent, 0);
        }
        return (MapNativeColor(authored, "Group " + feature, groupId, report) ?? fallback, pattern);
    }

    private sealed record NativeShapeGroup(VisioShape Shell, VisioShape? Caption, double Left, double Bottom);
}
