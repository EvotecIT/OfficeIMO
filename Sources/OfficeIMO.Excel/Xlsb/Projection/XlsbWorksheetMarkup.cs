using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Handles SpreadsheetML worksheet children shared by projection and native save validation.</summary>
    internal static class XlsbWorksheetMarkup {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal static OfficeXmlNode Root(ExcelSheet sheet) {
            OfficeXmlNode root = sheet.WorksheetMetadataRoot;
            if (root.IsNone) throw new InvalidDataException($"Worksheet '{sheet.Name}' has no worksheet root.");
            return root;
        }

        internal static OfficeXmlNode Child(OfficeXmlNode worksheet, string localName) =>
            worksheet.Child(Spreadsheet, localName);

        internal static OfficeXmlNode Create(OfficeXmlNode parent, string localName) =>
            parent.CreateElement(Spreadsheet, localName);

        internal static OfficeXmlNode Append(OfficeXmlNode parent, string localName) =>
            parent.Append(Create(parent, localName));

        /// <summary>The root element of a part's SpreadsheetML, with the Excel 2010 and 2013 settings that the codecs know.</summary>
        internal static OfficeXmlNode Parse(byte[] markup) {
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table(), processMarkupCompatibility: true,
                supportsCompatibilityNamespace: static uri => uri is "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" or "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>The root element of a new part.</summary>
        internal static OfficeXmlNode CreateRoot(string localName) {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, localName);
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>Compares a projected child with the document's direct children of the same name.</summary>
        internal static bool MatchesChild(OfficeXmlNode worksheet, string localName, OfficeXmlNode expected) {
            var children = worksheet.Children(Spreadsheet, localName).GetEnumerator();
            if (!children.MoveNext()) return expected.IsNone;
            OfficeXmlNode actual = children.Current;
            return !expected.IsNone && !children.MoveNext() && XlsbProjectionXmlComparer.SameContent(actual, expected);
        }
    }
}
