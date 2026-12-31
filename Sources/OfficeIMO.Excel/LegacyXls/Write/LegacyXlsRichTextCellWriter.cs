using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.OpenXml.Internal;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsRichTextCellWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        internal static bool TryGetCellRichTextRuns(
            ExcelSavedCell cell,
            LegacyXlsWriter.SharedStringLookup sharedStrings,
            LegacyXlsFontTable fontTable,
            out string? text,
            out IReadOnlyList<LegacyXlsTextFormattingRun> formattingRuns,
            out string? reason) {
            text = null;
            formattingRuns = Array.Empty<LegacyXlsTextFormattingRun>();
            reason = null;

            OfficeXmlNode container = cell.InlineString;
            if (container.IsNone && LegacyXlsWriter.ReadCellType(cell) == "s") {
                container = sharedStrings.Find(LegacyXlsWriter.ReadCellValueText(cell));
            }

            if (container.Child(Spreadsheet, "rPh").Exists || container.Child(Spreadsheet, "phoneticPr").Exists) {
                string? address = cell.Reference;
                reason = $"phonetic cell text at {(string.IsNullOrWhiteSpace(address) ? "a worksheet cell" : address)}";
                return false;
            }
            if (container.Child(Spreadsheet, "r").IsNone) return true;
            return TryCollectRuns(container, fontTable, fontTable.GetCellFontIndex(LegacyXlsWriter.ReadCellStyleIndex(cell)), out text, out formattingRuns, out reason);
        }

        private static bool TryCollectRuns(
            OfficeXmlNode container,
            LegacyXlsFontTable fontTable,
            ushort cellFont,
            out string? text,
            out IReadOnlyList<LegacyXlsTextFormattingRun> formattingRuns,
            out string? reason) {
            text = null;
            formattingRuns = Array.Empty<LegacyXlsTextFormattingRun>();
            reason = null;

            var builder = new StringBuilder();
            var collectedRuns = new List<LegacyXlsTextFormattingRun>();
            foreach (OfficeXmlNode run in container.Children(Spreadsheet, "r")) {
                if (!SupportsRunMetadata(run, out reason)) {
                    return false;
                }

                string runText = ReadTextElement(run.Child(Spreadsheet, "t"));
                if (runText.Length == 0) {
                    continue;
                }

                if (builder.Length + runText.Length > 32767) {
                    reason = "rich-text cell lengths outside BIFF8 limits";
                    return false;
                }

                if (!fontTable.TryGetRichTextFontIndex(run.Child(Spreadsheet, "rPr"), out ushort fontIndex, out reason, cellFont)) {
                    return false;
                }

                ushort startCharacter = checked((ushort)builder.Length);
                // Text before the first formatting run is in the font of the cell.
                if (fontIndex != (collectedRuns.Count == 0 ? cellFont : collectedRuns[collectedRuns.Count - 1].FontIndex)) {
                    collectedRuns.Add(new LegacyXlsTextFormattingRun(startCharacter, fontIndex));
                }

                builder.Append(runText);
            }

            if (collectedRuns.Count == 0) {
                return true;
            }

            text = builder.ToString();
            formattingRuns = collectedRuns;
            return true;
        }

        private static bool SupportsRunMetadata(OfficeXmlNode run, out string? reason) {
            reason = "rich-text cell run metadata";
            if (run.HasAttributes || ExcelBinaryMarkup.HasUnsupportedFormattingCollectionContent(run)) return false;
            foreach (OfficeXmlNode child in run.Children()) {
                if (!child.Is(Spreadsheet, "rPr") && !child.Is(Spreadsheet, "t")) return false;
            }
            if (run.Child(Spreadsheet, "t").NextSiblingNamed(Spreadsheet, "t").Exists) return false;
            reason = null;
            return true;
        }

        internal static string GetCellText(ExcelSavedCell cell, LegacyXlsWriter.SharedStringLookup sharedStrings, string? dataType, string rawValue) {
            return dataType switch {
                "s" => sharedStrings.GetText(rawValue),
                "inlineStr" when cell.StoredInlineText is string inline => Utilities.ExcelSanitizer.DecodeXString(inline),
                "inlineStr" => ReadTextContainer(cell.InlineString),
                "str" => Utilities.ExcelSanitizer.DecodeXString(rawValue),
                _ => rawValue
            };
        }

        private static string ReadTextContainer(OfficeXmlNode container) {
            OfficeXmlNode plainText = container.Child(Spreadsheet, "t");
            if (plainText.Exists) return ReadTextElement(plainText);

            string? first = null;
            StringBuilder? joined = null;
            foreach (OfficeXmlNode run in container.Children(Spreadsheet, "r")) {
                string text = ReadTextElement(run.Child(Spreadsheet, "t"));
                if (first == null) first = text;
                else (joined ??= new StringBuilder(first)).Append(text);
            }
            return joined?.ToString() ?? first ?? string.Empty;
        }

        private static string ReadTextElement(OfficeXmlNode text) {
            if (text.Exists && ExcelBinaryMarkup.HasUnsupportedScalarContent(text)) {
                // The cell keeps the element's text without the markup.
                LegacyXlsWriter.OmitOrRefuse(LegacyXlsWritePreflight.Codes.CellMarkup, null,
                    "Native XLS saving does not support markup inside an inline or rich-text cell's text element.");
            }
            return Utilities.ExcelSanitizer.DecodeXString(ReadScalarText(text));
        }

        internal static string ReadScalarText(OfficeXmlNode node) =>
            node.Tree is { } tree ? tree.GetInnerText(node.Node) : node.InnerText;
    }
}
