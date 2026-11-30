using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        /// A slide's notes slide part, created as the notes model first uses it when the slide has none.
        /// </summary>
        internal PowerPointPartRef EnsureNotesSlidePart(PowerPointSlide slide) {
            if (slide is not { IsPackageBacked: true, RemovedFromPackage: false, PackagePartName: { } slidePart })
                throw new InvalidOperationException("The slide does not belong to an editable presentation package.");
            if ((GetPackageNotes(slidePart) ?? TryRepairPackageNotes(slidePart) ?? TryCreatePackageNotes(slidePart)) == null)
                throw new InvalidDataException("The speaker notes part or its relationships could not be prepared.");
            PowerPointPartRef notes = slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
            return !notes.IsNone ? notes : throw new InvalidDataException("The slide has no speaker notes relationship.");
        }

        private const string NotesMasterContentType = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
        private const string ThemeContentType = "application/vnd.openxmlformats-officedocument.theme+xml";
        private const string NotesMasterRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster";

        private OfficeXmlTree? TryRepairPackageNotes(string slidePart) {
            if (EditablePackage is not { } package) return null;
            string? notes = FirstRelated(package, slidePart, PowerPointPartRef.NotesSlideRelationshipType, out _);
            if (notes == null || package.GetContentType(notes) != NotesSlideContentType ||
                PackageSlideList.ReadPresentation(package) is not { } slides) return null;
            OfficeXmlTree? content = GetPackageXml(notes);
            bool emptyNotes = content == null && package.TryGetBinaryLength(notes, out long size) && size == 0;
            if (!emptyNotes && (content == null || !content.IsElement(content.Root, OfficeXmlNamespaces.PresentationML, "notes")))
                return null;

            string? master = FirstRelated(package, slides.Main, NotesMasterRelationshipType, out string? masterId);
            if (master == null && HasRelationshipOfType(package, slides.Main, NotesMasterRelationshipType)) return null;
            if (master != null && (masterId == null || GetPackageXml(master) is not { } root ||
                !root.IsElement(root.Root, OfficeXmlNamespaces.PresentationML, "notesMaster"))) return null;
            bool needsSlide = !Relates(package, notes, slidePart);
            bool needsMaster = master == null || !Relates(package, notes, master);
            byte[]? themeContent = null;
            bool addPresentationTheme = false;
            if (master != null && FirstRelated(package, master, PowerPointPartRef.ThemeRelationshipType, out _) == null) {
                if (HasRelationshipOfType(package, master, PowerPointPartRef.ThemeRelationshipType)) return null;
                themeContent = ReadNotesMasterTheme(package, slides.Main, out addPresentationTheme);
                if (themeContent == null) return null;
            }

            using OfficeOpcEditablePackage.Edit edit = package.BeginEdit();
            // Capture the presentation part before editing its master list.
            package.GetXml(slides.Main);
            if (master == null && !TryAddPackageNotesMaster(package, slides, out master, out masterId, out _, rootedTargets: true)) return null;
            if (themeContent != null) AddNotesMasterTheme(package, master!, themeContent, rootedTargets: true,
                defaultThemeOwner: addPresentationTheme ? slides.Main : null);
            if (needsSlide) package.AddRelationship(notes, PowerPointPartRef.SlideRelationshipType, slidePart, id: NewRelationshipId());
            if (needsMaster) package.AddRelationship(notes, NotesMasterRelationshipType, master!, id: NewRelationshipId());
            EnsureNotesMasterId(slides.Presentation, masterId!);
            if (emptyNotes) {
                OfficeXmlTree blank = OfficeXmlTree.Create(package.Namespaces, OfficeXmlNamespaces.PresentationML, "notes", 32);
                WriteBlankNotes(blank);
                byte[] markup = blank.WriteFragment(blank.Root);
                package.ReplacePart(notes, markup, markup.Length);
                content = package.GetXml(notes);
            }
            edit.Commit();
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return content;
        }

        // The notes master the model adds: a body, slide image, date, slide number and footer placeholder, the standard
        // color map and en-US notes styles. Built when needed: a static field here would run in the class's static
        // constructor, which the SDK-bound members share.
        private static byte[] CreateDefaultNotesMaster() => Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"utf-8\"?>"
            + "<p:notesMaster xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">"
            + "<p:cSld><p:bg><p:bgPr><a:noFill /></p:bgPr></p:bg><p:spTree>"
            + "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"Notes Group Shape\" /><p:cNvGrpSpPr /><p:nvPr /></p:nvGrpSpPr>"
            + "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\" /><a:ext cx=\"0\" cy=\"0\" /><a:chOff x=\"0\" y=\"0\" /><a:chExt cx=\"0\" cy=\"0\" /></a:xfrm></p:grpSpPr>"
            + NotesMasterPlaceholder(2, "Notes Placeholder", "body", 1, true)
            + NotesMasterPlaceholder(3, "Slide Image Placeholder", "sldImg", 2, false)
            + NotesMasterPlaceholder(4, "Date Placeholder", "dt", 3, true)
            + NotesMasterPlaceholder(5, "Slide Number Placeholder", "sldNum", 4, true)
            + NotesMasterPlaceholder(6, "Footer Placeholder", "ftr", 5, true)
            + "</p:spTree></p:cSld>"
            + "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" "
            + "accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\" />"
            + "<p:notesStyle>" + string.Concat(Enumerable.Range(1, 9).Select(level => "<a:lvl" + level + "pPr><a:defRPr lang=\"en-US\" /></a:lvl" + level + "pPr>")) + "</p:notesStyle>"
            + "</p:notesMaster>");

        private static string NotesMasterPlaceholder(int id, string name, string type, int index, bool endProperties) =>
            "<p:sp><p:nvSpPr><p:cNvPr id=\"" + id + "\" name=\"" + name + "\" /><p:cNvSpPr /><p:nvPr><p:ph type=\"" + type + "\" idx=\"" + index + "\" /></p:nvPr></p:nvSpPr>"
            + "<p:spPr /><p:txBody><a:bodyPr /><a:lstStyle />" + (endProperties ? "<a:p><a:endParaRPr lang=\"en-US\" /></a:p>" : "<a:p />") + "</p:txBody></p:sp>";

        // Adds the default notes master with a copy of the presentation's theme, relates it to the presentation and lists
        // it there, as the model does when it first needs one.
        private bool TryAddPackageNotesMaster(OfficeOpcEditablePackage package, PackageSlideList slides,
            out string? master, out string? relationship, out bool addedPresentationTheme, bool rootedTargets = false) {
            master = relationship = null;
            byte[]? themeContent = ReadNotesMasterTheme(package, slides.Main, out addedPresentationTheme);
            if (themeContent == null) return false;
            rootedTargets |= addedPresentationTheme;
            string masterPart = NextPartName(package, NotesMasterContentType, "/ppt/notesMasters/notesMaster", ".xml");
            package.CreateBinaryPart(masterPart, NotesMasterContentType, CreateDefaultNotesMaster());
            relationship = package.AddRelationship(slides.Main, NotesMasterRelationshipType,
                rootedTargets ? masterPart : OfficeOpcPartNames.GetRelativeTarget(slides.Main, masterPart), id: NewRelationshipId());
            AddNotesMasterTheme(package, masterPart, themeContent, rootedTargets,
                defaultThemeOwner: addedPresentationTheme ? slides.Main : null);
            EnsureNotesMasterId(slides.Presentation, relationship);
            master = masterPart;
            return true;
        }

        private static byte[]? ReadNotesMasterTheme(OfficeOpcEditablePackage package, string presentation, out bool addPresentationTheme) {
            string? part = FirstRelated(package, presentation, PowerPointPartRef.ThemeRelationshipType, out _);
            addPresentationTheme = part == null && !HasRelationshipOfType(package, presentation, PowerPointPartRef.ThemeRelationshipType);
            return part != null ? package.ReadPartBytes(part) : addPresentationTheme ? PowerPointPackageModel.DefaultThemeBytes : null;
        }

        private void AddNotesMasterTheme(OfficeOpcEditablePackage package, string master, byte[] content, bool rootedTargets,
            string? defaultThemeOwner = null) {
            AttachTheme(master);
            if (defaultThemeOwner != null) AttachTheme(defaultThemeOwner);

            void AttachTheme(string owner) {
                string theme = NextPartName(package, ThemeContentType, PartDirectory(owner) + "theme/theme", ".xml");
                package.CreateBinaryPart(theme, ThemeContentType, content);
                package.AddRelationship(owner, PowerPointPartRef.ThemeRelationshipType,
                    rootedTargets ? theme : OfficeOpcPartNames.GetRelativeTarget(owner, theme), id: NewRelationshipId());
            }
        }

        private static OfficeXmlNode EnsureNotesMasterId(OfficeXmlTree presentation, string relationship) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const int r = OfficeXmlNamespaces.Relationships;
            var root = new OfficeXmlNode(presentation, presentation.Root);
            OfficeXmlNode list = root.GetOrAddChild(p, "notesMasterIdLst", PPresentationView.Order);
            foreach (OfficeXmlNode entry in list.Children(p, "notesMasterId")) {
                if (entry.Attribute(r, "id") == relationship) return default;
            }
            OfficeXmlNode added = list.InsertBefore(list.CreateElement(p, "notesMasterId"), list.Child(p, "extLst"));
            added.SetAttribute(r, "id", relationship);
            return added;
        }

        // A relationship id as the SDK makes them: R and sixteen hex digits.
        internal static string NewRelationshipId() => "R" + Guid.NewGuid().ToString("N").Substring(0, 16);
    }
}
