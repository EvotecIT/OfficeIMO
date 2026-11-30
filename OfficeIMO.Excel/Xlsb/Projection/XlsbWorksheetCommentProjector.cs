using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Read;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects native legacy comments and their optional VML drawing with the original relationship ids.</summary>
    internal static class XlsbWorksheetCommentProjector {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal static void Apply(ExcelSheet sheet, XlsbSheet source, XlsbStylesheet? stylesheet, XlsbRelatedPartProjector relatedParts) {
            XlsbComments? comments = source.Comments;
            if (comments == null) return;
            sheet.InstallLegacyComments(comments.RelationshipId, Create(comments, stylesheet));
            if (comments.VmlPartName == null || comments.VmlRelationshipId == null) return;
            relatedParts.ProjectWorksheetPart(ExcelPartRef.Worksheet(sheet), comments.VmlPartName,
                XlsbCommentRelationships.VmlDrawing, comments.VmlRelationshipId);
            XlsbWorksheetMarkup.Append(XlsbWorksheetMarkup.Root(sheet), "legacyDrawing")
                .SetAttribute(OfficeXmlNamespaces.Relationships, "id", comments.VmlRelationshipId);
        }

        private static OfficeXmlNode Create(XlsbComments source, XlsbStylesheet? stylesheet) {
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "comments");
            var root = new OfficeXmlNode(tree, tree.Root);
            OfficeXmlNode authors = XlsbWorksheetMarkup.Append(root, "authors");
            foreach (string author in source.Authors)
                XlsbWorksheetMarkup.Append(authors, "author").SetInnerText(author);
            OfficeXmlNode list = XlsbWorksheetMarkup.Append(root, "commentList");
            foreach (XlsbComment item in source.Items) {
                OfficeXmlNode comment = XlsbWorksheetMarkup.Append(list, "comment");
                comment.SetAttribute("ref", ExcelA1.CellReference(item.Row, item.Column));
                comment.SetUInt32Attribute("authorId", checked((uint)item.AuthorIndex));
                WriteText(XlsbWorksheetMarkup.Append(comment, "text"), item, stylesheet);
            }
            return root;
        }

        // A StrRun covers its text up to the next run. Text before the first run has no run properties.
        internal static OfficeXmlNode CreateText(XlsbComment source, XlsbStylesheet? stylesheet) {
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "text");
            var root = new OfficeXmlNode(tree, tree.Root);
            WriteText(root, source, stylesheet);
            return root;
        }

        private static void WriteText(OfficeXmlNode root, XlsbComment source, XlsbStylesheet? stylesheet) {
            string text = source.Text;
            XlsbTextRun[]? runs = source.Runs;
            if (runs == null || runs.Length == 0) {
                AppendRun(root, text, null);
                return;
            }
            if (runs[0].Start > 0) AppendRun(root, text.Substring(0, runs[0].Start), null);
            for (int index = 0; index < runs.Length; index++) {
                int start = runs[index].Start;
                int end = index + 1 < runs.Length ? runs[index + 1].Start : text.Length;
                ushort font = runs[index].Font;
                XlsbFont? fontSource = stylesheet != null && font < stylesheet.Fonts.Count ? stylesheet.Fonts[font] : null;
                AppendRun(root, text.Substring(start, end - start), fontSource);
            }
        }

        private static void AppendRun(OfficeXmlNode parent, string text, XlsbFont? font) {
            OfficeXmlNode run = XlsbWorksheetMarkup.Append(parent, "r");
            if (font != null) XlsbStylesheetMarkup.WriteFont(XlsbWorksheetMarkup.Append(run, "rPr"), font, run: true);
            OfficeXmlNode value = XlsbWorksheetMarkup.Append(run, "t");
            value.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            value.SetInnerText(Utilities.ExcelSanitizer.EncodeXString(text));
        }
    }
}
