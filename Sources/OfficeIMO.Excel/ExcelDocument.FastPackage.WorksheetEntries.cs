using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using System.IO.Compression;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private const int FastWorksheetNamespace = OfficeXmlNamespaces.SpreadsheetML;

        private static void WriteWorksheetEntry(ExcelPackageArchive archive, FastWorksheetPackageModel model) {
            string partEntryName = model.WorksheetPath;
            var worksheet = model.Worksheet;
            string dimension = worksheet.Child(FastWorksheetNamespace, "dimension").Attribute("ref") ?? ExcelSheet.ComputeSheetDimensionReference(model.Grid);
            var builder = new System.Text.StringBuilder(4096);
            using var stream = archive.OpenEntry(partEntryName, CompressionLevel.Fastest);
            using var writer = new StreamWriter(stream, Utf8NoBom);

            builder.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            builder.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"");
            if (model.RequiresRelationshipNamespace) {
                builder.Append(" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"");
            }

            builder.Append(">");
            WriteBuilderAndClear(writer, builder);
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "sheetPr"));

            builder.Append("<dimension ref=\"");
            AppendXmlEscaped(builder, dimension);
            builder.Append("\"/>");
            WriteBuilderAndClear(writer, builder);

            OfficeXmlNode views = worksheet.Child(FastWorksheetNamespace, "sheetViews");
            if (views.Exists) WriteOptionalElement(writer, views);
            else writer.Write(ExcelSheet.DefaultSheetViewsXml);
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "sheetFormatPr"));

            var columns = worksheet.Child(FastWorksheetNamespace, "cols");
            if (columns.Exists) {
                AppendColumns(builder, columns);
                WriteBuilderAndClear(writer, builder);
            }

            writer.Write("<sheetData>");

            model.Grid.EnsureRowPositions();
            foreach (ExcelGridRow row in model.Grid.Rows) {
                AppendSimpleRowStart(builder, row);
                int stored = 0;
                foreach (ExcelGridCell cell in row.MarkupCellsBesideStoredFormulas) {
                    int preceding = row.CompactsBefore(cell);
                    while (stored < preceding) {
                        AppendSimpleCompactCell(builder, row.CompactCellAt(stored++), row);
                    }
                    ExcelGridFormula? formula = cell.CellFormula;
                    AppendSimpleCell(builder, cell.Reference, cell.StyleIndex, cell.ValueType, cell.ValueText, formula?.Text, formula, cell.InlineString);
                }
                while (stored < row.CompactCount) AppendSimpleCompactCell(builder, row.CompactCellAt(stored++), row);
                builder.Append("</row>");
                WriteBuilderAndClear(writer, builder);
            }

            writer.Write("</sheetData>");
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "sheetCalcPr"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "sheetProtection"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "protectedRanges"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "scenarios"));

            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "autoFilter"));

            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "sortState"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "mergeCells"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "phoneticPr"));
            foreach (OfficeXmlNode formatting in worksheet.Children(FastWorksheetNamespace, "conditionalFormatting"))
                WriteOptionalElement(writer, formatting);
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "dataValidations"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "hyperlinks"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "printOptions"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "pageMargins"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "pageSetup"));
            OfficeXmlNode printText = worksheet.Child(FastWorksheetNamespace, "headerFooter");
            if (printText.Exists)
                writer.Write(ExcelXmlPartWriter.SerializePreservingLineEndings(xml => ExcelPartRef.WriteMarkup(printText, xml)));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "rowBreaks"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "colBreaks"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "cellWatches"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "ignoredErrors"));
            WriteOptionalElement(writer, worksheet.Child(FastWorksheetNamespace, "drawing"));

            var tableParts = worksheet.Child(FastWorksheetNamespace, "tableParts");
            if (tableParts.Exists && model.TablePartPaths.Count > 0) {
                builder.Append("<tableParts count=\"");
                AppendInvariant(builder, model.TablePartPaths.Count);
                builder.Append("\">");
                foreach (var tablePart in tableParts.Children(FastWorksheetNamespace, "tablePart")) {
                    string? id = tablePart.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    if (id == null || !model.TablePartPaths.ContainsKey(id)) {
                        continue;
                    }

                    builder.Append("<tablePart r:id=\"");
                    AppendXmlEscaped(builder, id);
                    builder.Append("\"/>");
                }

                builder.Append("</tableParts>");
                WriteBuilderAndClear(writer, builder);
            }

            writer.Write("</worksheet>");
        }

        private static void WriteBuilderAndClear(StreamWriter writer, System.Text.StringBuilder builder) {
            if (builder.Length == 0) {
                return;
            }

#if NET6_0_OR_GREATER
            writer.Write(builder);
#else
            writer.Write(builder.ToString());
#endif
            builder.Clear();
            if (builder.Capacity > 65536) {
                builder.Capacity = 4096;
            }
        }

        private static void WriteOptionalElement(StreamWriter writer, OfficeXmlNode element) {
            if (element.Exists) writer.Write(ExcelPartRef.ReadMarkupText(element));
        }

        private static void AppendColumns(System.Text.StringBuilder builder, OfficeXmlNode columns) {
            var attributes = new List<OfficeXmlAttribute>();
            string? Attribute(string name) {
                foreach (OfficeXmlAttribute item in attributes) {
                    if (item.LocalName == name && item.NamespaceUri.Length == 0) return item.Value;
                }
                return null;
            }

            builder.Append("<cols>");
            foreach (var column in columns.Children(FastWorksheetNamespace, "col")) {
                attributes.Clear();
                column.CollectAttributes(attributes);
                builder.Append("<col");
                AppendUIntAttribute(builder, "min", Attribute("min") is string min ? XmlConvert.ToUInt32(min) : null);
                AppendUIntAttribute(builder, "max", Attribute("max") is string max ? XmlConvert.ToUInt32(max) : null);
                if (Attribute("width") is string width) {
                    builder.Append(" width=\"");
                    builder.Append(InvariantNumberText.Get(XmlConvert.ToDouble(width)));
                    builder.Append('"');
                }

                AppendBooleanAttribute(builder, "bestFit", Attribute("bestFit") is string bestFit ? XmlConvert.ToBoolean(bestFit) : null);
                AppendBooleanAttribute(builder, "customWidth", Attribute("customWidth") is string customWidth ? XmlConvert.ToBoolean(customWidth) : null);
                AppendBooleanAttribute(builder, "hidden", Attribute("hidden") is string hidden ? XmlConvert.ToBoolean(hidden) : null);
                AppendUIntAttribute(builder, "style", Attribute("style") is string style ? XmlConvert.ToUInt32(style) : null);
                AppendUIntAttribute(builder, "outlineLevel", Attribute("outlineLevel") is string outline ? XmlConvert.ToByte(outline) : null);
                AppendBooleanAttribute(builder, "collapsed", Attribute("collapsed") is string collapsed ? XmlConvert.ToBoolean(collapsed) : null);
                AppendBooleanAttribute(builder, "phonetic", Attribute("phonetic") is string phonetic ? XmlConvert.ToBoolean(phonetic) : null);
                builder.Append("/>");
            }

            builder.Append("</cols>");
        }

        private static void AppendSimpleRowStart(System.Text.StringBuilder builder, ExcelGridRow row) {
            builder.Append("<row");
            AppendUIntAttribute(builder, "r", row.RowIndex);
            AppendBooleanAttribute(builder, "hidden", row.Hidden);
            if (row.Height != null) {
                builder.Append(" ht=\"");
                builder.Append(InvariantNumberText.Get(row.Height.Value));
                builder.Append('"');
            }

            AppendBooleanAttribute(builder, "customHeight", row.CustomHeight);
            AppendUIntAttribute(builder, "outlineLevel", row.OutlineLevel);
            AppendBooleanAttribute(builder, "collapsed", row.Collapsed);
            builder.Append('>');
        }

        private static void AppendSimpleCompactCell(System.Text.StringBuilder builder, in ExcelStoredCell cell, ExcelGridRow row) {
            // A stored cell's reference is letters and digits, written as they are formed.
            builder.Append("<c r=\"");
            ExcelA1.AppendCellReference(builder, row.EffectiveIndex, cell.Column);
            builder.Append('"');
            if (cell.Type == ExcelStoredCellType.InlineString) {
                if (cell.HasStyle) builder.Append(" s=\"").Append(InvariantNumberText.Get(cell.Style)).Append('"');
                builder.Append(" t=\"inlineStr\">");
                AppendPlainInlineString(builder, cell.Value!, cell.PreservesSpace ? "preserve" : null);
                builder.Append("</c>");
                return;
            }
            AppendSimpleCellBody(builder, cell.HasStyle ? cell.Style : null, cell.ValueType, cell.Value, cell.FormulaText, null, default);
        }

        private static void AppendSimpleCell(
            System.Text.StringBuilder builder, string? reference, uint? style, ExcelCellValueType? type,
            string? value, string? formulaText, ExcelGridFormula? formula, OfficeXmlNode inline) {
            builder.Append("<c");
            if (reference != null) {
                builder.Append(" r=\"");
                AppendXmlEscaped(builder, reference);
                builder.Append('"');
            }
            AppendSimpleCellBody(builder, style, type, value, formulaText, formula, inline);
        }

        /// <summary>
        /// Writes a cell's attributes and content. A stored formula has text and no markup; a markup formula with
        /// attributes keeps them.
        /// </summary>
        private static void AppendSimpleCellBody(
            System.Text.StringBuilder builder, uint? style, ExcelCellValueType? type,
            string? value, string? formulaText, ExcelGridFormula? formula, OfficeXmlNode inline) {
            if (style is uint index) {
                builder.Append(" s=\"").Append(InvariantNumberText.Get(index)).Append('"');
            }
            if (inline.Exists) type = ExcelCellValueType.InlineString;
            if (type is ExcelCellValueType kind) {
                builder.Append(" t=\"").Append(kind.ToOpenXmlToken()).Append('"');
            }
            builder.Append('>');
            if (formula != null && formula.Markup.HasAttributes) {
                AppendAttributedFormula(builder, formula);
            } else if (formulaText != null) {
                builder.Append("<f>");
                AppendXmlEscaped(builder, formulaText);
                builder.Append("</f>");
            }
            if (inline.Exists) {
                if (!TryAppendPlainInlineString(builder, inline)) {
                    builder.Append(Utf8NoBom.GetString(inline.OuterXmlPreservingMarkup()));
                }
            } else if (value is { Length: 0 }) {
                builder.Append("<v/>");
            } else if (value != null) {
                builder.Append("<v>");
                AppendXmlEscaped(builder, value);
                builder.Append("</v>");
            }
            builder.Append("</c>");
        }

        private static void AppendAttributedFormula(System.Text.StringBuilder builder, ExcelGridFormula formula) {
            OfficeXmlNode markup = formula.Markup;
            foreach (OfficeXmlAttribute attribute in markup.Attributes()) {
                if (attribute.NamespaceUri.Length == 0 && Array.IndexOf(ExcelWorksheetGridSerializer.FormulaAttributes, attribute.LocalName) >= 0) continue;
                builder.Append(Utf8NoBom.GetString(markup.OuterXmlPreservingMarkup()));
                return;
            }
            builder.Append("<x:f");
            foreach (string name in ExcelWorksheetGridSerializer.FormulaAttributes) {
                if (markup.Attribute(name) is not string value) continue;
                builder.Append(' ').Append(name).Append("=\"");
                AppendXmlEscaped(builder, value);
                builder.Append('"');
            }
            builder.Append(" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"");
            string text = formula.Text;
            if (text.Length == 0) {
                builder.Append(" />");
                return;
            }
            builder.Append('>');
            AppendXmlEscaped(builder, text, escapeQuotes: false);
            builder.Append("</x:f>");
        }

        private static void WriteTextEntry(ExcelPackageArchive archive, string path, string text) {
            string partEntryName = path;
            using var stream = archive.OpenEntry(partEntryName, CompressionLevel.Fastest);
            using var writer = new StreamWriter(stream, Utf8NoBom);
            writer.Write(text);
        }

        private static void AppendUIntAttribute(System.Text.StringBuilder builder, string name, uint? value) {
            if (value == null) {
                return;
            }

            builder.Append(' ');
            builder.Append(name);
            builder.Append("=\"");
            AppendInvariant(builder, value.Value);
            builder.Append('"');
        }

        private static void AppendBooleanAttribute(System.Text.StringBuilder builder, string name, bool? value) {
            if (value == null) {
                return;
            }

            builder.Append(' ');
            builder.Append(name);
            builder.Append("=\"");
            builder.Append(value.Value ? '1' : '0');
            builder.Append('"');
        }

        private static void AppendInvariant(System.Text.StringBuilder builder, int value)
            => builder.Append(InvariantNumberText.Get(value));

        private static void AppendInvariant(System.Text.StringBuilder builder, uint value)
            => builder.Append(InvariantNumberText.Get(value));

        private static XmlWriter CreateFastXmlWriter(Stream stream, bool preserveLineEndings = false) =>
            XmlWriter.Create(stream, new XmlWriterSettings {
                Encoding = Utf8NoBom,
                CloseOutput = false,
                Indent = false,
                OmitXmlDeclaration = false,
                NewLineHandling = preserveLineEndings ? NewLineHandling.Entitize : NewLineHandling.Replace
            });

        private static void AppendXmlEscaped(System.Text.StringBuilder builder, string text, bool escapeQuotes = true) {
            for (int i = 0; i < text.Length; i++) {
                char ch = text[i];
                switch (ch) {
                    case '&':
                        builder.Append("&amp;");
                        break;
                    case '<':
                        builder.Append("&lt;");
                        break;
                    case '>':
                        builder.Append("&gt;");
                        break;
                    case '"' when escapeQuotes:
                        builder.Append("&quot;");
                        break;
                    case '\'' when escapeQuotes:
                        builder.Append("&apos;");
                        break;
                    case '\r':
                        builder.Append("&#xD;");
                        break;
                    default:
                        builder.Append(ch);
                        break;
                }
            }
        }
    }
}
