using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private sealed record LayoutNotePart(string Name, string? ContentType, byte[] Bytes);

    internal Action CapturePackageLayoutNotesRollback(PowerPointSlide slide) {
        OfficeOpcEditablePackage package = EditablePackage ??
            throw new InvalidOperationException("Layout notes require an editable presentation.");
        string main = PresentationPartRef.Name;
        string owner = slide.PartRef.Name;
        string? notes = FirstRelated(package, owner, PowerPointPartRef.NotesSlideRelationshipType, out _);
        string? master = FirstRelated(package, main, NotesMasterRelationshipType, out _);
        const int p = OfficeXmlNamespaces.PresentationML;
        OfficeXmlNode masterIds = master == null ? PresentationPartRef.Root.Child(p, "notesMasterIdLst") : default;
        OfficeXmlNode retainedMasterIds = masterIds.IsNone ? default : masterIds.Clone();
        LayoutNotePart? previousNotes = notes == null ? null : CaptureLayoutNotePart(package, notes);
        string? notesRelationships = notes == null ? null : OfficeOpcPartNames.GetRelationshipsPartName(notes);
        LayoutNotePart? previousRelationships = notesRelationships == null || !package.PartExists(notesRelationships)
            ? null : CaptureLayoutNotePart(package, notesRelationships);
        HashSet<string>? previousTargets = notes == null ? null : LayoutNoteTargets(package, notes);
        var previousSounds = new List<LayoutNotePart>();
        if (notes != null) {
            foreach (OfficeOpcRelationship edge in ReadLayoutNoteRelationships(package, notes)) {
                if (edge.Type == AudioDataRelationshipType && !edge.IsExternal && edge.TargetPartName is { } target &&
                    package.PartExists(target)) previousSounds.Add(CaptureLayoutNotePart(package, target));
            }
        }

        return () => {
            OfficeOpcEditablePackage editable = EditablePackage ??
                throw new InvalidOperationException("Layout notes require an editable presentation.");
            if (previousNotes == null) {
                RemoveLayoutNoteRelationship(editable, owner, PowerPointPartRef.NotesSlideRelationshipType);
            } else if (editable.PartExists(owner)) {
                HashSet<string> currentTargets = LayoutNoteTargets(editable, previousNotes.Name);
                foreach (LayoutNotePart sound in previousSounds) RestoreLayoutNotePart(editable, sound);
                RestoreLayoutNotePart(editable, previousNotes);
                if (previousRelationships != null) RestoreLayoutNotePart(editable, previousRelationships);
                else editable.DeletePart(notesRelationships!);
                InvalidatePackageRelationships();
                foreach (string target in currentTargets.Except(previousTargets!, OfficeAsciiIgnoreCaseComparer.Instance)) {
                    if (editable.PartExists(target)) PruneDetachedPartGraph(editable, target);
                }
            }
            if (master == null && !Slides.Any(item =>
                    FirstRelated(editable, item.PartRef.Name, PowerPointPartRef.NotesSlideRelationshipType, out _) != null) &&
                RemoveLayoutNoteRelationship(editable, main, NotesMasterRelationshipType)) {
                OfficeXmlNode root = PresentationPartRef.Root;
                OfficeXmlNode current = root.Child(p, "notesMasterIdLst");
                if (!current.IsNone) current.Tree!.RemoveKeepingAdjacentMarkup(current.Node);
                if (!retainedMasterIds.IsNone) root.InsertOrdered(retainedMasterIds.Clone(), PPresentationView.Order);
            }
            MarkPackageEdited();
        };
    }

    private static LayoutNotePart CaptureLayoutNotePart(OfficeOpcEditablePackage package, string name) =>
        new(PackageGraphPartName(package, name), package.GetContentType(name), package.ReadPartBytesForSave(name));

    private static void RestoreLayoutNotePart(OfficeOpcEditablePackage package, LayoutNotePart snapshot) {
        if (package.PartExists(snapshot.Name)) {
            if (!snapshot.Bytes.SequenceEqual(package.ReadPartBytesForSave(snapshot.Name)))
                package.ReplacePart(snapshot.Name, snapshot.Bytes, snapshot.Bytes.Length);
        } else {
            package.CreateBinaryPart(snapshot.Name, snapshot.ContentType, snapshot.Bytes);
        }
    }

    private static IReadOnlyList<OfficeOpcRelationship> ReadLayoutNoteRelationships(OfficeOpcEditablePackage package, string notes) =>
        ReadEditablePackageRelationships(package, notes) ?? throw new InvalidDataException("The speaker notes relationships are malformed.");

    private static HashSet<string> LayoutNoteTargets(OfficeOpcEditablePackage package, string notes) {
        var targets = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
        foreach (OfficeOpcRelationship edge in ReadLayoutNoteRelationships(package, notes)) {
            if (!edge.IsExternal && edge.Type != PowerPointPartRef.HyperlinkRelationshipType && edge.TargetPartName is { } target)
                targets.Add(PackageGraphPartName(package, target));
        }
        return targets;
    }

    private bool RemoveLayoutNoteRelationship(OfficeOpcEditablePackage package, string owner, string type) {
        if (FirstRelated(package, owner, type, out string? id) is not { } part || id == null) return false;
        OfficeXmlTree relationships = package.GetRelationships(owner);
        int index = FindRelationship(relationships, id);
        relationships.RemoveKeepingAdjacentMarkup(index);
        if (relationships.FirstChildOf(relationships.Root) == OfficeXmlTree.NoNode)
            package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(owner));
        InvalidatePackageRelationships();
        PruneDetachedPartGraph(package, part);
        return true;
    }
}
