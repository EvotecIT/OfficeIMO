using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.Utilities;
using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Xml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {

        private static void WriteWorksheetEntry(ExcelPackageArchive archive, FastWorksheetPackageModel model) {
            string partEntryName = model.WorksheetPath;
            var worksheet = model.Worksheet;
            string dimension = worksheet.SheetDimension?.Reference?.Value ?? ExcelSheet.ComputeSheetDimensionReference(model.Grid);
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
            WriteOptionalElement(writer, worksheet.GetFirstChild<SheetProperties>());

            builder.Append("<dimension ref=\"");
            AppendXmlEscaped(builder, dimension);
            builder.Append("\"/>");
            WriteBuilderAndClear(writer, builder);

            WriteOptionalElement(writer, worksheet.GetFirstChild<SheetViews>() ?? ExcelSheet.CreateDefaultSheetViews());
            WriteOptionalElement(writer, worksheet.GetFirstChild<SheetFormatProperties>());

            var columns = worksheet.GetFirstChild<Columns>();
            if (columns != null) {
                AppendColumns(builder, columns);
                WriteBuilderAndClear(writer, builder);
            }

            writer.Write("<sheetData>");

            model.Grid.EnsureRowPositions();
            foreach (ExcelGridRow row in model.Grid.Rows) {
                AppendSimpleRowStart(builder, row);
                int stored = 0;
                foreach (ExcelGridCell cell in row.MarkupCells) {
                    int preceding = row.CompactsBefore(cell);
                    while (stored < preceding) {
                        AppendSimpleCompactCell(builder, row.CompactCellAt(stored++), row);
                    }
                    AppendSimpleCell(builder, cell.Reference, cell.StyleIndex, cell.ValueType, cell.ValueText, cell.CellFormula, cell.InlineString);
                }
                while (stored < row.CompactCount) AppendSimpleCompactCell(builder, row.CompactCellAt(stored++), row);
                builder.Append("</row>");
                WriteBuilderAndClear(writer, builder);
            }

            writer.Write("</sheetData>");
            WriteOptionalElement(writer, worksheet.GetFirstChild<SheetCalculationProperties>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<SheetProtection>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.ProtectedRanges>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<Scenarios>());

            var autoFilter = worksheet.GetFirstChild<AutoFilter>();
            if (autoFilter != null) {
                writer.Write(autoFilter.OuterXml);
            }

            WriteOptionalElement(writer, worksheet.GetFirstChild<SortState>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<MergeCells>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<PhoneticProperties>());
            WriteOptionalElements<DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting>(writer, worksheet);
            WriteOptionalElement(writer, worksheet.GetFirstChild<DataValidations>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<Hyperlinks>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<PrintOptions>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<PageMargins>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<PageSetup>());
            if (worksheet.GetFirstChild<HeaderFooter>() is { } printText) {
                writer.Write(ExcelXmlPartWriter.SerializePreservingLineEndings(printText.WriteTo));
            }
            WriteOptionalElement(writer, worksheet.GetFirstChild<RowBreaks>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<ColumnBreaks>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<CellWatches>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.IgnoredErrors>());
            WriteOptionalElement(writer, worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Drawing>());

            var tableParts = worksheet.GetFirstChild<TableParts>();
            if (tableParts != null && model.TablePartPaths.Count > 0) {
                builder.Append("<tableParts count=\"");
                AppendInvariant(builder, model.TablePartPaths.Count);
                builder.Append("\">");
                foreach (var tablePart in tableParts.Elements<TablePart>()) {
                    string? id = tablePart.Id?.Value;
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

        private static void WriteOptionalElement(StreamWriter writer, OpenXmlElement? element) {
            if (element != null) {
                writer.Write(element.OuterXml);
            }
        }

        private static void WriteOptionalElements<TElement>(StreamWriter writer, OpenXmlElement parent)
            where TElement : OpenXmlElement {
            foreach (var element in parent.Elements<TElement>()) {
                writer.Write(element.OuterXml);
            }
        }

        private static void AppendColumns(System.Text.StringBuilder builder, Columns columns) {
            builder.Append("<cols>");
            foreach (var column in columns.Elements<Column>()) {
                builder.Append("<col");
                AppendUIntAttribute(builder, "min", column.Min);
                AppendUIntAttribute(builder, "max", column.Max);
                if (column.Width != null) {
                    builder.Append(" width=\"");
                    builder.Append(InvariantNumberText.Get(column.Width.Value));
                    builder.Append('"');
                }

                AppendBooleanAttribute(builder, "bestFit", column.BestFit);
                AppendBooleanAttribute(builder, "customWidth", column.CustomWidth);
                AppendBooleanAttribute(builder, "hidden", column.Hidden);
                AppendUIntAttribute(builder, "style", column.Style);
                AppendByteAttribute(builder, "outlineLevel", column.OutlineLevel);
                AppendBooleanAttribute(builder, "collapsed", column.Collapsed);
                AppendBooleanAttribute(builder, "phonetic", column.Phonetic);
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
            AppendByteAttribute(builder, "outlineLevel", row.OutlineLevel);
            AppendBooleanAttribute(builder, "collapsed", row.Collapsed);
            builder.Append('>');
        }

        private static void AppendSimpleCompactCell(System.Text.StringBuilder builder, in ExcelStoredCell cell, ExcelGridRow row) {
            string reference = ExcelA1.CellReference(row.EffectiveIndex, cell.Column);
            AppendSimpleCell(builder, reference, cell.HasStyle ? cell.Style : null, cell.ValueType, cell.Value, null, default);
        }

        private static void AppendSimpleCell(
            System.Text.StringBuilder builder, string? reference, uint? style, ExcelCellValueType? type,
            string? value, ExcelGridFormula? formula, OfficeXmlNode inline) {
            builder.Append("<c");
            if (reference != null) {
                builder.Append(" r=\"");
                AppendXmlEscaped(builder, reference);
                builder.Append('"');
            }
            if (style is uint index) {
                builder.Append(" s=\"").Append(InvariantNumberText.Get(index)).Append('"');
            }
            if (inline.Exists) type = ExcelCellValueType.InlineString;
            if (type is ExcelCellValueType kind) {
                builder.Append(" t=\"").Append(kind.ToOpenXmlToken()).Append('"');
            }
            builder.Append('>');
            if (formula != null) {
                if (formula.Markup.HasAttributes) {
                    AppendAttributedFormula(builder, formula);
                } else {
                    builder.Append("<f>");
                    AppendXmlEscaped(builder, formula.Text);
                    builder.Append("</f>");
                }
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

        private static void AppendUIntAttribute(System.Text.StringBuilder builder, string name, UInt32Value? value) {
            if (value == null) {
                return;
            }

            builder.Append(' ');
            builder.Append(name);
            builder.Append("=\"");
            AppendInvariant(builder, value.Value);
            builder.Append('"');
        }

        private static void AppendByteAttribute(System.Text.StringBuilder builder, string name, ByteValue? value) {
            if (value == null) {
                return;
            }

            builder.Append(' ');
            builder.Append(name);
            builder.Append("=\"");
            AppendInvariant(builder, value.Value);
            builder.Append('"');
        }

        private static void AppendBooleanAttribute(System.Text.StringBuilder builder, string name, BooleanValue? value) {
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
