using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private static void ProjectLegacyNotesPage(LegacyPptImportParts parts, PowerPointSlide slide,
            LegacyPptNotesPage source, IReadOnlyDictionary<uint, PowerPointPartRef> slidePartsByLegacyId,
            LegacyPptSoundProjectionContext soundContext) {
            PowerPointPartRef owner = slide.PartRef;
            if (!owner.IsSdk && owner.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType).IsNone) {
                parts.Document.TryCreatePackageNotes(owner.Name, rootedTargets: true);
            }
            slide.Notes.Text = source.Text;
            PowerPointPartRef part = slide.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
            if (part.IsNone) throw new InvalidDataException("The projected slide has no notes part.");
            OfficeXmlNode target = part.Root;
            const int presentation = LegacyPptXml.P;
            if (!target.Is(presentation, "notes")) {
                throw new InvalidDataException("The projected notes part has no NotesSlide root.");
            }

            OfficeXmlNode data = target.Child(presentation, "cSld");
            if (source.Shapes.Count > 0) {
                OfficeXmlNode replacement = target.CreateElement(presentation, "cSld");
                replacement.SetAttribute("name", "Binary Notes Page");
                WriteLegacyShapeTree(replacement.AddP("spTree"), part, source.Shapes, source.ConnectorRules,
                    slidePartsByLegacyId, soundContext);
                data = PowerPointLayoutNativeText.Replace(target, presentation, "cSld", replacement, PNotesSlideView.Order);
            }
            ApplyLegacyRoundTripTheme(parts, part, source.RoundTripTheme);
            target.SetBooleanAttribute("showMasterSp", source.FollowsMasterObjects);
            if (!source.FollowsMasterColorScheme && source.ColorScheme != null && source.RoundTripTheme?.ThemeXml == null) {
                ApplyLegacyColorSchemeOverride(parts, part, part.RelatedPart(LegacyNotesMasterRelationshipType), source.ColorScheme);
            }
            if (!source.FollowsMasterBackground && data.Exists) {
                if (source.Background != null) ApplyLegacyBackground(part, data, source.Background);
                else if (source.ColorScheme != null) ApplyLegacyBackground(data, source.ColorScheme.Background);
            }
            part.SaveRootEdited();
        }
    }
}
