using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects decoded Table parts as table definition parts that keep their native relationship ids.</summary>
    internal static class XlsbWorksheetTableProjector {
        /// <summary>Adds one table definition part per table that the worksheet's tableParts element lists.</summary>
        /// <remarks>The tableParts element itself is a decoded feature element; call this after it is appended.</remarks>
        internal static void Apply(ExcelSheet sheet, XlsbSheet source) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(source);
            foreach (OfficeXmlNode reference in TableReferences(source)) {
                XlsbTable table = source.Tables[reference.Attribute(OfficeXmlNamespaces.Relationships, "id")!];
                sheet.InstallProjectedTable(table.RelationshipId, table.Definition);
            }
        }

        /// <summary>Writes table parts and their worksheet relationship references in the owned package.</summary>
        internal static void Apply(OfficeOpcEditablePackage package, string owner, OfficeXmlNode worksheet, XlsbSheet source, ref int index) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            const string type = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
            foreach (OfficeXmlNode feature in source.FeatureElements) {
                if (feature.Is(spreadsheet, "tableParts")) worksheet.Append(feature);
            }
            foreach (OfficeXmlNode reference in TableReferences(source)) {
                XlsbTable table = source.Tables[reference.Attribute(OfficeXmlNamespaces.Relationships, "id")!];
                string partName;
                do {
                    partName = "/xl/tables/table" + (++index).ToString(CultureInfo.InvariantCulture) + ".xml";
                } while (package.PartExists(partName));
                package.CreateBinaryPart(partName, type, table.Definition.OuterXmlPreservingMarkup());
                package.AddRelationship(owner, XlsbWorksheetTableWriter.RelationshipType,
                    OfficeOpcPartNames.GetRelativeTarget(owner, partName), id: table.RelationshipId);
            }
        }

        /// <summary>
        /// Pairs the table parts of a loaded worksheet with the source tables of the same relationship and table id. Source
        /// tables without a pair were removed, and table parts without one were added.
        /// </summary>
        internal static IReadOnlyList<(ExcelPartRef Part, XlsbTable Source)> Pair(ExcelSheet sheet, XlsbSheet source) {
            var result = new List<(ExcelPartRef, XlsbTable)>();
            ExcelPartRef worksheet = ExcelPartRef.Worksheet(sheet);
            foreach (OfficeXmlNode reference in XlsbWorksheetMarkup.Root(sheet).Child(OfficeXmlNamespaces.SpreadsheetML, "tableParts")
                .Children(OfficeXmlNamespaces.SpreadsheetML, "tablePart")) {
                string? id = reference.Attribute(OfficeXmlNamespaces.Relationships, "id");
                ExcelPartRef definition = worksheet.GetPartById(id);
                if (definition.Kind == ExcelPartKind.Table && source.Tables.TryGetValue(id!, out XlsbTable? table)
                    && XlsbWorkbookMarkup.ReadUInt32(definition.Root, "id") == table.Id) result.Add((definition, table));
            }
            return result;
        }

        private static OfficeXmlNode.ChildList TableReferences(XlsbSheet source) =>
            source.FeatureElements.SingleOrDefault(element => element.Is(OfficeXmlNamespaces.SpreadsheetML, "tableParts"))
                .Children(OfficeXmlNamespaces.SpreadsheetML, "tablePart");
    }
}
