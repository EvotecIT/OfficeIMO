using OfficeIMO.Excel.OpenXml;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Write;
using Extension = OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordTree.Extension;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Translates PivotTable parts (MS-XLSB 2.1.7.40) to and from SpreadsheetML pivotTableDefinition parts.</summary>
    internal sealed class XlsbPivotTableCodec {
        internal const string ContentType = "application/vnd.ms-excel.pivotTable";
        internal const string ProjectedContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
        internal const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "pivotTable";
        internal const string Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        internal const string Excel2013 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
        private const string PivotDefaults = "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout";
        // FRTProductVersion as Excel writes it around records of the version that introduced them.
        internal const ushort Version2010 = 0x0E02, Version2013 = 0x0F03, Version2016 = 0x1100, Version2016Pivot = 0x1103;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int BrtBeginAFilter = 161, BrtEndAFilter = 162, BrtBeginFilterColumn = 163, BrtEndFilterColumn = 164, BrtBeginFilters = 165, BrtEndFilters = 166, BrtFilter = 167, BrtSxFilter15 = 2079;
        private const uint AllItems = 0x001000FE, PreviousItem = 0x00100100;

        private static readonly string[] ItemTypes = {
            "data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP", "grand", "blank"
        };
        private static readonly string[] SubtotalFlags = {
            "sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal", "minSubtotal", "productSubtotal", "countSubtotal",
            "stdDevSubtotal", "stdDevPSubtotal", "varSubtotal", "varPSubtotal"
        };
        private static readonly string[] Functions = { "sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp" };
        private static readonly string[] ShowDataAs = { "normal", "difference", "percent", "percentDiff", "runTotal", "percentOfRow", "percentOfCol", "percentOfTotal", "index" };
        private static readonly string[] ShowDataAs2010 = {
            "percentOfParentRow", "percentOfParentCol", "percentOfParent", "percentOfRunningTotal", "rankAscending", "rankDescending"
        };
        private static readonly string[] Allocations = { "equalAllocation", "equalIncrement", "weightedAllocation", "weightedIncrement" };
        private static readonly string[] AreaTypes = { "none", "normal", "data", "all", "origin", "button", "topRight" };
        // PivotFilterType (2.5.104) starts at 1.
        private static readonly string[] FilterTypes = {
            "count", "percent", "sum", "captionEqual", "captionNotEqual", "captionBeginsWith", "captionNotBeginsWith", "captionEndsWith",
            "captionNotEndsWith", "captionContains", "captionNotContains", "captionGreaterThan", "captionGreaterThanOrEqual", "captionLessThan",
            "captionLessThanOrEqual", "captionBetween", "captionNotBetween", "valueEqual", "valueNotEqual", "valueGreaterThan",
            "valueGreaterThanOrEqual", "valueLessThan", "valueLessThanOrEqual", "valueBetween", "valueNotBetween", "dateEqual", "dateOlderThan",
            "dateNewerThan", "dateBetween", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth",
            "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4",
            "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", "dateNotEqual", "dateOlderThanOrEqual",
            "dateNewerThanOrEqual", "dateNotBetween"
        };

        private readonly XlsbRecordTree _tree;
        private readonly ExcelSheet? _sheet;

        private XlsbPivotTableCodec(XlsbRecordTree tree, ExcelSheet? sheet) {
            _tree = tree;
            _sheet = sheet;
        }

        /// <summary>Encodes a pivotTableDefinition element. Throws <see cref="NotSupportedException"/> for content without a record.</summary>
        /// <param name="markup">The definition.</param>
        /// <param name="sheet">The worksheet of the PivotTable.</param>
        /// <param name="context">The worksheet as it is written, or null when a caller only asks whether the PivotTable can be written.</param>
        internal static byte[] Write(byte[] markup, ExcelSheet sheet, XlsbWorksheetFeatureContext? context = null) {
            OfficeXmlNode definition = XlsbWorksheetMarkup.Parse(markup);
            if (context != null) LeaveOutExtendedRules(definition, context);
            XlsbDifferentialFormats.Require(definition, sheet);
            var tree = new XlsbRecordTree();
            new XlsbPivotTableCodec(tree, sheet).Definition(definition);
            return tree.ToArray();
        }

        /// <summary>Decodes a PivotTable part. Throws <see cref="InvalidDataException"/> for content the element can't hold.</summary>
        internal static byte[] Read(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options, out int skippedExtensions) {
            var tree = new XlsbRecordTree(records, options);
            OfficeXmlNode definition = XlsbWorksheetMarkup.CreateRoot("pivotTableDefinition");
            new XlsbPivotTableCodec(tree, null).Definition(definition);
            skippedExtensions = tree.SkippedExtensions;
            return definition.OuterXml();
        }

        /// <summary>
        /// Leaves out the scope of rules that refer to other sheets. The worksheet has them in the Excel 2010 form, and a PivotTable
        /// can only name ordinary rules here. Such a rule keeps formatting the cells it covers now.
        /// </summary>
        private static void LeaveOutExtendedRules(OfficeXmlNode definition, XlsbWorksheetFeatureContext context) {
            OfficeXmlNode formats = definition.Child(Spreadsheet, "conditionalFormats");
            if (formats.IsNone) return;
            var extended = new HashSet<string?>(context.WorksheetMarkup.Children(Spreadsheet, "conditionalFormatting").ToList()
                .SelectMany(static collection => collection.Children(Spreadsheet, "cfRule").ToList())
                .Where(rule => XlsbWorksheetConditionalFormattingWriter.NeedsExtendedForm(rule, context)).Select(static rule => rule.Attribute("priority")));
            foreach (OfficeXmlNode format in formats.Children(Spreadsheet, "conditionalFormat").ToList()) {
                if (!extended.Contains(format.Attribute("priority"))) continue;
                XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.PivotTable, context.Sheet,
                    $"A conditional formatting rule of pivot table '{definition.Attribute("name")}' refers to another sheet, so native XLSB generation cannot let it follow the pivot table.");
                format.Remove();
            }
            if (formats.Children(Spreadsheet, "conditionalFormat").Count == 0) formats.Remove();
        }

        private void Definition(OfficeXmlNode definition) => _tree.Root(definition, 280, 315, ViewFields, view => {
            _tree.Each(view, "location", 314, 313, static fields => {
                (int row, int column) = fields.Range("ref");
                Offset(fields, "firstHeaderRow", row);
                Offset(fields, "firstDataRow", row);
                Offset(fields, "firstDataCol", column);
                fields.Number("rowPageCount", 4, 0);
                fields.Number("colPageCount", 4, 0);
            });
            _tree.Collection(view, "pivotFields", "pivotField", 287, 288, fields => _tree.Each(fields, "pivotField", 285, 286, FieldFields, FieldContent));
            Indexes(view, "rowFields", 309, 310);
            Lines(view, "rowItems", 299, 300);
            Indexes(view, "colFields", 311, 312);
            Lines(view, "colItems", 301, 302);
            _tree.Collection(view, "pageFields", "pageField", 291, 292, fields => _tree.Each(fields, "pageField", 289, 290, static field => {
                field.Number("fld", 4, signed: true);
                field.Number("item", 4, AllItems);
                field.Number("hier", 4, -1, signed: true, always: true);
                field.HasFlag("name");
                field.HasFlag("cap");
                field.Unused(6);
                field.Text("name");
                field.Text("cap");
            }));
            _tree.Collection(view, "dataFields", "dataField", 295, 296, fields => _tree.Each(fields, "dataField", 293, 294, DataFieldFields, DataFieldContent));
            _tree.Collection(view, "formats", "format", 305, 306, formats => _tree.Each(formats, "format", 303, 304, static format => {
                format.Choice("action", 2, new[] { "blank", "formatting" }, "formatting");
                format.Number("dxfId", 4, uint.MaxValue);
            }, Area));
            _tree.Collection(view, "conditionalFormats", "conditionalFormat", 560, 561, formats => _tree.Each(formats, "conditionalFormat", 558, 559, static format => {
                format.Choice("scope", 4, new[] { "selection", "data", "field" }, "selection");
                format.Choice("type", 4, new[] { "none", "all", "row", "column" }, "none");
                format.Number("priority", 4);
            }, format => _tree.Collection(format, "pivotAreas", "pivotArea", 641, 642, Area)));
            _tree.Collection(view, "chartFormats", "chartFormat", 483, 484, formats => _tree.Each(formats, "chartFormat", 481, 482, static format => {
                format.Number("chart", 4);
                format.Number("format", 4);
                format.Flag("series", false);
                format.Unused(7);
                format.Unused(24);
            }, Area));
            Style(view);
            _tree.Collection(view, "filters", "filter", 599, 600, filters => _tree.Each(filters, "filter", 601, 602, FilterFields, FilterContent));
            Extensions(view,
                new Extension(ExcelExtensionUris.PivotTable2010, Excel2010, "x14", "pivotTableDefinition", Version2010, 1062, 1063, static fields => {
                    fields.Flag("fillDownLabelsDefault", false);
                    fields.Flag("visualTotalsForSets", false);
                    fields.Flag("enableEdit", false);
                    fields.Flag("autoApply", false);
                    fields.NotFlag("hideValuesRow", false);
                    fields.Flag("calculatedMembersInFilters", false);
                    fields.Unused(2);
                    fields.Choice("allocationMethod", 4, Allocations, "equalAllocation");
                    fields.OptionalText("altText");
                    fields.OptionalText("altTextSummary");
                    fields.OptionalText("weightExpression");
                }),
                new Extension(ExcelExtensionUris.PivotTableDefaults, PivotDefaults, "xpdl", "pivotTableDefinition16", Version2016Pivot, 5000, 5001, static fields => {
                    fields.Flag("EnabledSubtotalsDefault", true);
                    fields.Unused(7);
                    fields.Flag("SubtotalsOnTopDefault", true);
                    fields.Unused(7);
                    fields.Flag("InsertBlankRowDefault", false);
                    fields.Unused(7);
                }, hasHeader: false),
                // The specification has these numbers and one byte of flags. Excel writes the records above.
                new Extension(ExcelExtensionUris.PivotTableDefaults, PivotDefaults, "xpdl", "pivotTableDefinition16", Version2016, 1064, 1065, static fields => {
                    fields.Flag("EnabledSubtotalsDefault", true);
                    fields.Flag("SubtotalsOnTopDefault", true);
                    fields.Flag("InsertBlankRowDefault", false);
                    fields.Unused(5);
                }));
            if (_sheet == null) Positions(view);
        });

        /// <summary>A row or column of the report, which the record counts from the edge of the sheet and the element from the edge of the report.</summary>
        private static void Offset(XlsbRecordFields fields, string name, int origin) {
            if (!fields.Reading) {
                fields.WriteUnsigned(checked((uint)((fields.Element.UInt32Attribute(name) ?? throw fields.Unsupported(name)) + origin)), 4);
                fields.Ignore(name);
                return;
            }
            // Positions turns it into a distance once the fields are known.
            fields.Element.SetUInt32Attribute(name, fields.ReadUnsigned(4));
        }

        /// <summary>
        /// Turns the stored positions of a report into distances from its corner. Version 4.1.0 stored the distances. It also gave
        /// fields without a number format the highest number, where Excel writes 0, which tells its reports apart. In a report
        /// without such a field, a value before the corner can only be a distance.
        /// </summary>
        private static void Positions(OfficeXmlNode view) {
            bool distances = false;
            foreach (string collection in new[] { "pivotFields", "dataFields" }) {
                foreach (OfficeXmlNode field in view.Child(Spreadsheet, collection).Children()) {
                    if (field.UInt32Attribute("numFmtId") != uint.MaxValue) continue;
                    field.SetAttribute("numFmtId", null);
                    distances = true;
                }
            }
            OfficeXmlNode location = view.Child(Spreadsheet, "location");
            if (distances || !XlsbPayloadWriter.TryParseRange(location.Attribute("ref") ?? string.Empty, out int row, out int column, out _, out _)) return;
            (string Name, uint Origin)[] values = { ("firstHeaderRow", (uint)row - 1), ("firstDataRow", (uint)row - 1), ("firstDataCol", (uint)column - 1) };
            if (values.Any(value => location.UInt32Attribute(value.Name) < value.Origin)) return;
            foreach ((string name, uint origin) in values) location.SetUInt32Attribute(name, (location.UInt32Attribute(name) ?? origin) - origin);
        }

        private void Extensions(OfficeXmlNode element, params Extension[] known) => _tree.Extensions(element, XlsbWriteLoss.Codes.PivotTable, _sheet, known);

        private static void ViewFields(XlsbRecordFields view) {
            view.Number("createdVersion", 1, 0);
            view.Flag("showItems", true);
            view.Flag("editData", false);
            view.Flag("disableFieldList", false);
            view.Unused(1);
            view.NotFlag("showCalcMbrs", true);
            view.NotFlag("visualTotals", true);
            view.Flag("showMultipleLabel", true);
            view.Unused(1);
            view.NotFlag("showDataDropDown", true);
            view.Unused(3);
            view.NotFlag("showDrill", true);
            view.Flag("printDrill", false);
            view.Flag("showMemberPropertyTips", true);
            view.NotFlag("showDataTips", true);
            view.BitNumber("indent", 7, 1);
            view.NotFlag("showHeaders", true);
            view.NotFlag("showDropZones", true);
            view.Unused(1);
            view.Flag("showEmptyRow", false);
            view.Flag("showEmptyCol", false);
            view.Flag("enableWizard", true);
            view.Flag("enableDrill", true);
            view.Flag("enableFieldProperties", true);
            view.Flag("preserveFormatting", true);
            view.Flag("useAutoFormatting", false);
            view.Flag("showError", false);
            view.Flag("showMissing", true);
            view.Flag("pageOverThenDown", false);
            view.Flag("subtotalHiddenItems", false);
            view.Flag("rowGrandTotals", true);
            view.Flag("colGrandTotals", true);
            view.Flag("fieldPrintTitles", false);
            view.Unused(1, 1U);
            view.Flag("itemPrintTitles", false);
            view.Flag("mergeItem", false);
            view.HasFlag("dataCaption");
            view.HasFlag("grandTotalCaption");
            view.HasFlag("pageStyle");
            view.HasFlag("pivotTableStyle");
            view.HasFlag("vacatedStyle");
            view.Flag("applyNumberFormats", false);
            view.Flag("applyFontFormats", false);
            view.Flag("applyAlignmentFormats", false);
            view.Flag("applyBorderFormats", false);
            view.Flag("applyPatternFormats", false);
            view.Flag("applyWidthHeightFormats", false);
            view.HasFlag("tag");
            view.Unused(1);
            view.Flag("compact", true);
            view.Flag("outline", false);
            view.Flag("outlineData", false);
            view.Flag("compactData", true);
            view.NotFlag("gridDropZones", false);
            view.Flag("published", false);
            view.HasFlag("errorCaption", inverted: true);
            view.HasFlag("missingCaption", inverted: true);
            view.NotFlag("immersive", true);
            view.NotFlag("multipleFieldFilters", true);
            view.HasFlag("rowHeaderCaption");
            view.HasFlag("colHeaderCaption");
            view.Flag("fieldListSortAscending", false);
            view.Unused(1);
            view.NotFlag("customListSort", true);
            view.Unused(17);
            view.BooleanCode("dataOnRows", 8, false, whenFalse: 2U, whenTrue: 1U);
            view.Number("pageWrap", 1, 0);
            view.Number("updatedVersion", 1, 0);
            view.Number("minRefreshableVersion", 1, 0);
            view.Number("dataPosition", 4, -1, signed: true);
            view.Number("autoFormatId", 2, 1);
            view.Unused(16);
            view.Number("chartFormat", 4, 0);
            view.Number("cacheId", 4);
            view.RequiredText("name");
            view.Text("dataCaption");
            view.Text("grandTotalCaption");
            view.Text("errorCaption");
            view.Text("missingCaption");
            view.Text("pageStyle");
            view.Text("pivotTableStyle");
            view.Text("vacatedStyle");
            view.Text("tag");
            view.Text("colHeaderCaption");
            view.Text("rowHeaderCaption");
            // Both speak about multidimensional sources, which no supported cache has.
            view.Ignore("asteriskTotals", "mdxSubqueries");
        }

        private static void FieldFields(XlsbRecordFields field) {
            field.BitChoice("axis", 3, (string.Empty, 0U), ("axisRow", 1U), ("axisCol", 2U), ("axisPage", 4U));
            field.Flag("dataField", false);
            field.Unused(4);
            field.Flag("defaultSubtotal", true);
            foreach (string name in SubtotalFlags) field.Flag(name, false);
            field.Unused(4);
            field.Flag("allDrilled", false);
            field.NotFlag("showDropDowns", true);
            field.Flag("hiddenLevel", false);
            field.HasFlag("uniqueMemberProperty");
            field.Flag("compact", true);
            field.HasFlag("name");
            field.HasFlag("subtotalCaption");
            field.Flag("dataSourceSort", false);
            field.Number("numFmtId", 4, 0);
            field.Flag("dragToRow", true);
            field.Flag("dragToCol", true);
            field.Flag("dragToPage", true);
            field.Flag("dragOff", true);
            field.Flag("dragToData", true);
            field.Flag("showAll", true);
            field.Flag("outline", true);
            field.Flag("insertBlankRow", false);
            field.Flag("subtotalTop", true);
            field.Flag("serverField", false);
            field.Unused(1);
            field.Flag("insertPageBreak", false);
            // fAutoSort, then fAscendSort, which is set without a sort order too.
            field.BitChoice("sortType", 2, ("manual", 2U), ("ascending", 3U), ("descending", 1U), ("manual", 0U));
            field.Flag("autoShow", false);
            field.Flag("topAutoShow", true);
            field.Flag("hideNewItems", false);
            field.Flag("measureFilter", false);
            field.NotFlag("includeNewItemsInFilter", false);
            field.Flag("multipleItemSelectionAllowed", false);
            field.Flag("nonAutoSortDefault", false);
            field.Flag("showPropCell", false);
            field.Flag("showPropTip", false);
            field.Flag("showPropAsCaption", false);
            field.Flag("defaultAttributeDrillState", false);
            field.Unused(7);
            field.Number("itemPageCount", 4, 10, signed: true);
            field.Number("rankBy", 4, -1, signed: true);
            field.Text("name");
            field.Text("subtotalCaption");
            field.Text("uniqueMemberProperty");
        }

        private void FieldContent(OfficeXmlNode field) {
            _tree.Collection(field, "items", "item", 283, 284, items => _tree.Each(items, "item", 282, 281, static item => {
                item.Choice("t", 1, ItemTypes, "data");
                item.Flag("h", false);
                item.NotFlag("sd", true);
                item.Flag("f", false);
                item.Flag("m", false);
                item.HasFlag("n");
                item.Flag("d", false);
                item.Flag("c", false);
                item.NotFlag("e", true);
                item.Unused(8);
                item.Number("x", 4, -1, signed: true);
                item.Text("n");
            }));
            _tree.Each(field, "autoSortScope", 459, 460, static _ => { }, Area);
            Extensions(field, new Extension(ExcelExtensionUris.PivotField2010, Excel2010, "x14", "pivotField", Version2010, 1061, 0, static fields => {
                fields.Flag("fillDownLabels", false);
                fields.Unused(31);
                fields.Flag("ignore", false);
                fields.Unused(31);
            }));
        }

        private static void DataFieldFields(XlsbRecordFields field) {
            field.Number("fld", 4, signed: true);
            field.Choice("subtotal", 4, Functions, "sum");
            field.Choice("showDataAs", 4, ShowDataAs, "normal");
            field.Number("baseField", 4, -1, signed: true);
            field.Number("baseItem", 4, PreviousItem);
            field.Number("numFmtId", 4, 0);
            field.HasFlag("name");
            field.Unused(7);
            field.Text("name");
        }

        private void DataFieldContent(OfficeXmlNode field) => Extensions(field,
            new Extension(ExcelExtensionUris.PivotDataField2010, Excel2010, "x14", "dataField", Version2010, 1044, 0, static fields => {
                fields.Choice("pivotShowAs", 4, ShowDataAs2010, string.Empty, firstCode: 9U);
                fields.Number("sourceField", 4, -1, signed: true);
                fields.HasFlag("uniqueName");
                fields.Unused(7);
                fields.Text("uniqueName");
            }),
            new Extension(ExcelExtensionUris.PivotDataField2013, Excel2013, "x15", "dataField", Version2013, 2136, 0, static fields => {
                fields.Flag("isCountDistinct", false);
                fields.Unused(7);
            }));

        /// <summary>A list of pivot field positions, which is one record.</summary>
        private void Indexes(OfficeXmlNode view, string name, int begin, int end) => _tree.Each(view, name, begin, end, static fields => {
            uint count = XlsbRecordTree.Count(fields, "field");
            if (fields.Reading) {
                for (uint index = 0; index < count; index++) XlsbWorksheetMarkup.Append(fields.Element, "field").SetInt32Attribute("x", unchecked((int)fields.ReadUnsigned(4)));
                fields.Element.SetUInt32Attribute("count", count);
            } else {
                foreach (OfficeXmlNode field in fields.Element.Children(Spreadsheet, "field")) {
                    fields.WriteUnsigned(unchecked((uint)(field.Int32Attribute("x") ?? throw fields.Unsupported("field"))), 4);
                }
            }
        }, _ => _tree.Declare("field"));

        /// <summary>The rows or columns of the report, each with the items that start on it.</summary>
        private void Lines(OfficeXmlNode view, string name, int begin, int end) => _tree.Collection(view, name, "i", begin, end, lines =>
            _tree.Each(lines, "i", 297, 298, static line => {
                line.Number("r", 2, 0);
                line.Choice("t", 1, ItemTypes, "data");
                line.Unused(8);
                XlsbRecordTree.Count(line, "x");
                line.Number("i", 4, 0, signed: true);
            }, line => {
                _tree.Declare("x");
                if (_tree.Reading) {
                    if (_tree.NextType != 388) return;
                    XlsbRecord record = _tree.Take();
                    if (record.Data.Length % 4 != 0) throw new InvalidDataException("The items of a pivot table row or column are damaged.");
                    for (int offset = 0; offset < record.Data.Length; offset += 4) {
                        uint item = BitConverter.ToUInt32(record.Data, offset);
                        OfficeXmlNode node = XlsbWorksheetMarkup.Append(line, "x");
                        if (item != 0U) node.SetUInt32Attribute("v", item);
                    }
                    if (_tree.Take().Type != 389) throw new InvalidDataException("The items of a pivot table row or column are not closed.");
                } else if (line.Child(Spreadsheet, "x").Exists) {
                    using var payload = new MemoryStream();
                    foreach (OfficeXmlNode item in line.Children(Spreadsheet, "x")) {
                        XlsbPayloadWriter.WriteUInt32(payload, item.Attribute("v") is string value ? XmlConvert.ToUInt32(value) : 0U);
                    }
                    _tree.Write(388, payload.ToArray());
                    _tree.Write(389, Array.Empty<byte>());
                }
            }));

        private void Style(OfficeXmlNode view) {
            static void Fields(XlsbRecordFields style) {
                // Excel sets the flag for the first column, which the element doesn't have.
                style.Unused(1, 1U);
                style.Flag("showLastColumn", false);
                style.Flag("showRowStripes", false);
                style.Flag("showColStripes", false);
                style.Flag("showRowHeaders", false);
                style.Flag("showColHeaders", false);
                style.Unused(10);
                style.OptionalText("name");
            }

            const string name = "pivotTableStyleInfo";
            // The record is always there, the element only when the table has a style.
            if (!_tree.Reading && view.Child(Spreadsheet, name).IsNone) {
                _tree.Write(XlsbWorksheetTableWriter.BrtTableStyleClient, new byte[] { 0, 0, 0xFF, 0xFF, 0xFF, 0xFF });
                return;
            }
            if (_tree.Reading && _tree.NextType != XlsbWorksheetTableWriter.BrtTableStyleClient) throw new InvalidDataException("The pivot table has no style record.");
            _tree.Each(view, name, XlsbWorksheetTableWriter.BrtTableStyleClient, 0, Fields);
            OfficeXmlNode read = _tree.Reading ? view.Child(Spreadsheet, name) : default;
            if (read.Exists && !read.HasAttributes) read.Remove();
        }

        private void Area(OfficeXmlNode owner) => Area(_tree, owner);

        internal static void Area(XlsbRecordTree tree, OfficeXmlNode owner) => tree.Each(owner, "pivotArea", 247, 248, static area => {
            area.Number("field", 4, -1, signed: true);
            area.Choice("type", 1, AreaTypes, "normal");
            area.Flag("dataOnly", true);
            area.Flag("labelOnly", false);
            area.Flag("grandRow", false);
            area.Flag("grandCol", false);
            area.Flag("cacheIndex", false);
            area.Flag("outline", true);
            bool part = area.HasFlag("offset");
            area.Flag("collapsedLevelsAreSubtotals", false);
            area.BitChoice("axis", 4, (string.Empty, 0U), ("axisRow", 1U), ("axisCol", 2U), ("axisPage", 4U), ("axisValues", 8U));
            area.BitNumber("fieldPosition", 8, 0U);
            area.Unused(4);
            if (part) area.Range("offset");
        }, area => tree.Collection(area, "references", "reference", 249, 250, references => tree.Each(references, "reference", 251, 252, static reference => {
            reference.Number("field", 4, uint.MaxValue);
            uint count = XlsbRecordTree.Count(reference, "x");
            // itmtypeData covers what is no subtotal. Without a subtotal of its own the reference is about the items.
            bool subtotals = !reference.Reading && (reference.ReadBoolean("defaultSubtotal") == true || SubtotalFlags.Any(name => reference.ReadBoolean(name) == true));
            reference.Unused(1, subtotals ? 0U : 1U);
            reference.Flag("defaultSubtotal", false);
            foreach (string name in SubtotalFlags) reference.Flag(name, false);
            reference.Unused(3);
            reference.Flag("selected", true);
            reference.Unused(7);
            if (reference.Reading) reference.Element.SetUInt32Attribute("count", count);
            else if (reference.ReadBoolean("byPosition") == true || reference.ReadBoolean("relative") == true) throw reference.Unsupported("byPosition");
        }, reference => tree.Each(reference, "x", 382, 383, static item => item.Number("v", 4)))));

        private static void FilterFields(XlsbRecordFields filter) {
            filter.Number("fld", 4, signed: true);
            filter.Number("mpFld", 4, -1, signed: true);
            filter.Choice("type", 4, FilterTypes, string.Empty, firstCode: 1U);
            filter.Number("evalOrder", 4, 0, signed: true);
            filter.Number("id", 4);
            filter.Number("iMeasureFld", 4, -1, signed: true);
            filter.Number("iMeasureHier", 4, -1, signed: true);
            filter.HasFlag("name");
            filter.HasFlag("description");
            filter.HasFlag("stringValue1");
            filter.HasFlag("stringValue2");
            filter.Unused(12);
            filter.Text("name");
            filter.Text("description");
            filter.Text("stringValue1");
            filter.Text("stringValue2");
        }

        private void FilterContent(OfficeXmlNode filter) {
            _tree.Declare("autoFilter");
            if (_tree.Reading) {
                if (_tree.NextType == BrtBeginAFilter) ReadAutoFilter(filter);
            } else {
                foreach (OfficeXmlNode criteria in filter.Children(Spreadsheet, "autoFilter")) {
                    _tree.Output.AddRange(XlsbWorksheetAutoFilterWriter.CreateRecords(criteria, _sheet!));
                }
            }
            Extensions(filter, new Extension(ExcelExtensionUris.PivotFilterWholeDay, Excel2013, "x15", "pivotFilter", Version2013, BrtSxFilter15, 0, static fields => {
                fields.Flag("useWholeDay", false);
                fields.Unused(7);
            }, hasHeader: false));
        }

        private void ReadAutoFilter(OfficeXmlNode owner) {
            var range = new XlsbBinaryCursor(_tree.Take().Data);
            int[] edges = Enumerable.Range(0, 4).Select(_ => range.ReadInt32()).ToArray();
            if (edges.Any(static edge => edge is < 0 or >= 1_048_576)) throw new InvalidDataException("A pivot filter has an invalid range.");
            var filter = new XlsbAutoFilter(new XlsbCellRange(edges[0] + 1, edges[1] + 1, edges[2] + 1, edges[3] + 1));
            XlsbAutoFilterColumn? column = null;
            while (true) {
                XlsbRecord record = _tree.Take();
                if (record.Type == BrtEndAFilter) break;
                if (record.Type == BrtBeginFilterColumn) {
                    column = XlsbWorksheetAutoFilterReader.ReadColumn(record, filter);
                    filter.AddColumn(column);
                    continue;
                }
                if (column == null) throw new InvalidDataException($"Record {record.Type} of a pivot filter stands outside a column.");
                switch (record.Type) {
                    case BrtBeginFilters: XlsbWorksheetAutoFilterReader.ReadBeginFilters(record, column); break;
                    case BrtFilter: column.AddValue(XlsbWorksheetAutoFilterReader.ReadValue(record)); break;
                    case BrtEndFilters: break;
                    case BrtEndFilterColumn: column = null; break;
                    case XlsbAutoFilterCriteria.BrtAFilterDateGroupItem: XlsbWorksheetAutoFilterReader.ReadDateGroup(record, column); break;
                    case >= XlsbAutoFilterCriteria.BrtColorFilter and <= XlsbAutoFilterCriteria.BrtCustomFilter: XlsbWorksheetAutoFilterReader.ReadCriterion(record, column); break;
                    default: throw new InvalidDataException($"A pivot filter has the unexpected record {record.Type}.");
                }
            }
            if (filter.Columns.Any(static item => item.HasUnsupportedContent)) throw new InvalidDataException("A pivot filter has criteria that can't be shown.");
            XlsbWorksheetAutoFilterProjector.Append(owner, filter);
        }
    }
}
