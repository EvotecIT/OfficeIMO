using System.Xml;


namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// The parts streaming AutoFit reads from one serialized cell that has no parent row, rich text, formula or shared
        /// string: its style (0 when absent), its type, its value text and, for an inline string, its single text element.
        /// </summary>
        internal readonly struct AutoFitCellParts {
            internal AutoFitCellParts(uint styleIndex, ExcelCellValueType? dataType, string value, string? inlineText) {
                StyleIndex = styleIndex;
                DataType = dataType;
                Value = value;
                InlineText = inlineText;
            }

            internal uint StyleIndex { get; }
            internal ExcelCellValueType? DataType { get; }
            internal string Value { get; }
            internal string? InlineText { get; }

            /// <summary>Reads the direct children of a serialized worksheet cell and advances past it.</summary>
            internal static AutoFitCellParts Read(XmlReader reader) {
                uint style = reader.GetAttribute("s") is { } styleText ? XmlConvert.ToUInt32(styleText) : 0U;
                ExcelCellValueType? type = null;
                if (reader.GetAttribute("t") is { } token) {
                    if (!ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out ExcelCellValueType parsed))
                        throw new InvalidDataException("Unexpected cell type in the AutoFit spool.");
                    type = parsed;
                }

                int depth = reader.Depth;
                bool empty = reader.IsEmptyElement;
                string value = string.Empty;
                string? inlineText = null;
                reader.Read();
                if (!empty) {
                    while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth)) {
                        if (reader.NodeType != XmlNodeType.Element) {
                            reader.Read();
                        } else if (reader.NamespaceURI == SpreadsheetMainNamespace && reader.LocalName == "v" && reader.Depth == depth + 1) {
                            value = reader.ReadElementContentAsString();
                        } else if (reader.NamespaceURI == SpreadsheetMainNamespace && reader.LocalName == "is" && reader.Depth == depth + 1) {
                            inlineText = ReadInlineText(reader);
                        } else {
                            reader.Skip();
                        }
                    }
                    reader.Read();
                }
                return new AutoFitCellParts(style, type, value, inlineText);
            }

            private static string ReadInlineText(XmlReader reader) {
                string? result = null;
                int depth = reader.Depth;
                bool empty = reader.IsEmptyElement;
                reader.Read();
                if (empty) return string.Empty;
                while (!reader.EOF && !(reader.NodeType == XmlNodeType.EndElement && reader.Depth == depth)) {
                    if (reader.NodeType != XmlNodeType.Element) {
                        reader.Read();
                    } else if (reader.NamespaceURI == SpreadsheetMainNamespace && reader.LocalName == "t" && reader.Depth == depth + 1 && result == null) {
                        result = reader.ReadElementContentAsString();
                    } else {
                        reader.Skip();
                    }
                }
                reader.Read();
                return result ?? string.Empty;
            }
        }

        internal sealed partial class AutoFitWidthMeasurer {
            /// <summary>Measures a spooled cell without constructing a worksheet node.</summary>
            internal double MeasureCell(in AutoFitCellParts cell, ExcelDateSystem dateSystem, bool tableHeader, bool filterButton) {
                uint style = cell.StyleIndex;
                string text = TryGetDateAutoFitSample(cell.DataType, style, cell.Value, textContext, out string sample)
                    ? sample : GetAutoFitText(cell, dateSystem);
                double width = Measure(text, style);
                if (tableHeader) {
                    width = Math.Max(width, MeasureHeader(GetAutoFitText(cell, dateSystem), style, bold: true, filterButton));
                }

                return width;
            }

            private string GetAutoFitText(in AutoFitCellParts cell, ExcelDateSystem dateSystem) =>
                cell.DataType == ExcelCellValueType.InlineString
                    ? FormatAutoFitTextValue(Utilities.ExcelSanitizer.DecodeXString(cell.InlineText ?? string.Empty), cell.StyleIndex, textContext)
                    : cell.DataType == ExcelCellValueType.SharedString ? FormatAutoFitTextValue(string.Empty, cell.StyleIndex, textContext)
                    : ExcelSheet.GetAutoFitText(cell.DataType, cell.StyleIndex, cell.Value, textContext, dateSystem);
        }
    }
}
