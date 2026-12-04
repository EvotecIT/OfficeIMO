using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Tests {
    /// <summary>
    ///     AddImage keeps an image's aspect ratio inside the requested box. Tests about rendering an explicit,
    ///     deliberately mismatched frame restore that frame here.
    /// </summary>
    internal static class PowerPointTestPictures {
        internal static PowerPointImage WithFrame(this PowerPointImage picture, long left, long top, long width, long height) {
            picture.Left = OfficeLength.Emus(left);
            picture.Top = OfficeLength.Emus(top);
            picture.Width = OfficeLength.Emus(width);
            picture.Height = OfficeLength.Emus(height);
            return picture;
        }
    }

    /// <summary>
    ///     New presentations carry theme text styles, master placeholders and theme colours. Tests about a renderer's
    ///     behaviour for text with no inherited formatting remove those defaults first.
    /// </summary>
    internal static class PowerPointTestThemeDefaults {
        internal static void ClearThemeTextDefaults(this PowerPointDocument presentation) {
            const int p = OfficeXmlNamespaces.PresentationML;
            PowerPointPartRef part = presentation.PresentationPartRef;
            OfficeXmlNode root = part.Root;
            root.Child(p, "defaultTextStyle").Remove();
            root.AddOrdered(p, "defaultTextStyle", PPresentationView.Order);
            part.MarkEdited();
            foreach (PowerPointPartRef master in part.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType)) {
                OfficeXmlNode masterRoot = master.Root;
                masterRoot.Child(p, "txStyles").Remove();
                OfficeXmlNode styles = masterRoot.AddOrdered(p, "txStyles", PSlideMasterView.Order);
                styles.AppendNew(p, "titleStyle");
                styles.AppendNew(p, "bodyStyle");
                styles.AppendNew(p, "otherStyle");
                OfficeXmlNode tree = masterRoot.Child(p, "cSld").Child(p, "spTree");
                foreach (OfficeXmlNode shape in tree.Children(p, "sp").ToList()) shape.Remove();
                master.MarkEdited();
            }
        }
    }
}
