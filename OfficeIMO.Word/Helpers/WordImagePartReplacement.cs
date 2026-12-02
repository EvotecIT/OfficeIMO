using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

/// <summary>Stages media writes and applies them together after validation and encoding finish.</summary>
internal sealed partial class WordImagePartReplacement {
    internal WordImagePartReplacement(WordPartView part, byte[] original, byte[] candidate, string contentType) {
        Part = part;
        Original = original;
        Candidate = candidate;
        ContentType = contentType;
    }

    private WordPartView Part { get; }
    private byte[] Original { get; }
    private byte[] Candidate { get; }
    private string ContentType { get; }

    internal static void Apply(WordPackageView packageView, IReadOnlyList<WordImagePartReplacement> staged, CancellationToken token) {
        if (staged.Count == 0) return;
        if (packageView.IsSdk) {
            ApplySdk(packageView.Main!.SdkPart!, staged, token);
            return;
        }

        OfficeOpcEditablePackage package = packageView.OwnedPackage;
        using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
        var movedParts = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (WordImagePartReplacement item in staged) {
            token.ThrowIfCancellationRequested();
            if (item.Part.ContentType == item.ContentType) {
                package.ReplacePart(item.Part.PartName, item.Candidate, item.Candidate.Length);
            } else if (package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(item.Part.PartName))) {
                // A media part with its own relationships keeps its URI and relationship part.
                package.ReplacePart(item.Part.PartName, item.Candidate, item.Candidate.Length);
                package.SetOverride(item.Part.PartName, item.ContentType);
            } else {
                string target = WordPartView.CreateOwnedImagePart(package, item.ContentType, item.Candidate);
                movedParts.Add(OfficeOpcPackage.GetPartIdentity(item.Part.PartName), target);
            }
        }
        if (movedParts.Count > 0) {
            RetargetRelationships(package, movedParts, token);
            foreach (WordImagePartReplacement item in staged) {
                if (movedParts.ContainsKey(OfficeOpcPackage.GetPartIdentity(item.Part.PartName))) package.DeletePart(item.Part.PartName);
            }
        }
        token.ThrowIfCancellationRequested();
        edit.Commit();
        packageView.Document?._ownedModel?.MarkChanged();
    }

    private static void RetargetRelationships(OfficeOpcEditablePackage package, Dictionary<string, string> movedParts,
        CancellationToken token) {
        const int rel = OfficeXmlNamespaces.PackageRelationships;
        const int none = OfficeXmlNamespaces.None;
        var retargeted = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (string name in package.PartNames) {
            token.ThrowIfCancellationRequested();
            if (!name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
            string? directory = OfficeOpcPartNames.GetRelationshipSourceDirectory(name);
            if (directory == null) continue;
            OfficeXmlTree tree = package.GetXml(name);
            if (!tree.IsElement(tree.Root, rel, "Relationships")) continue;
            for (int node = tree.FindChild(tree.Root, rel, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, rel, "Relationship")) {
                if (string.Equals(tree.GetAttribute(node, none, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? current = OfficeOpcPartNames.ResolveRelationshipTargetFrom(directory, tree.GetAttribute(node, none, "Target"));
                if (current == null) continue;
                string identity = OfficeOpcPackage.GetPartIdentity(current);
                if (movedParts.TryGetValue(identity, out string? target)) {
                    tree.SetAttribute(node, none, "Target", OfficeOpcPartNames.GetRelativeTarget(directory.TrimEnd('/') + "/source", target));
                    retargeted.Add(identity);
                }
            }
        }
        if (retargeted.Count != movedParts.Count)
            throw new InvalidDataException("A replaced image has no incoming package relationship.");
    }
}
