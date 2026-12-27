using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Finds the <c>p:oleObj</c> of a graphic frame. Since 2010, PowerPoint writes it twice in alternate content: once naming the
    /// VML shape that has its picture, and once with the picture itself.
    /// </summary>
    internal static class PowerPointOleMarkup {
        private const int P = OfficeXmlNamespaces.PresentationML, Mc = OfficeXmlNamespaces.MarkupCompatibility;

        internal static OfficeXmlNode Find(OfficeXmlNode frame) => FindIn(Data(frame));

        /// <summary>The object in the data of a graphic frame, with its picture where the file has one.</summary>
        internal static OfficeXmlNode FindIn(OfficeXmlNode data) {
            OfficeXmlNode ole = data.Child(P, "oleObj");
            if (ole.Exists) return ole;
            OfficeXmlNode first = default;
            foreach (OfficeXmlNode branch in data.Child(Mc, "AlternateContent").Children()) {
                if (branch.NamespaceId != Mc) continue;
                ole = branch.Child(P, "oleObj");
                if (ole.Child(P, "pic").Exists) return ole;
                if (first.IsNone) first = ole;
            }
            return first;
        }

        /// <summary>The object as the only one in its frame, so an edit does not leave a second, outdated copy.</summary>
        internal static OfficeXmlNode FindForEdit(OfficeXmlNode frame) {
            OfficeXmlNode data = Data(frame), alternate = data.Child(Mc, "AlternateContent"), ole = FindIn(data);
            if (ole.IsNone || alternate.IsNone || ole.Parent.Equals(data)) return ole;
            ole.Remove();
            ole = data.InsertBefore(ole, alternate);
            alternate.Remove();
            return ole;
        }

        private static OfficeXmlNode Data(OfficeXmlNode frame) =>
            frame.Child(OfficeXmlNamespaces.DrawingML, "graphic").Child(OfficeXmlNamespaces.DrawingML, "graphicData");
    }
}
