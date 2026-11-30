using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static IReadOnlyList<LegacyXlsWorksheetView> CreateWorksheetViews(ExcelSheet sheet, ExcelWorksheetViewInfo viewInfo, OfficeXmlNode sheetViews) {
            var views = new List<LegacyXlsWorksheetView>();
            foreach (OfficeXmlNode view in sheetViews.Children(ViewNamespace, "sheetView")) {
                views.Add(CreateWorksheetView(sheet, viewInfo, view, primary: views.Count == 0));
            }

            if (views.Count == 0) {
                views.Add(CreateWorksheetView(sheet, viewInfo, default, primary: true));
            }
            return views;
        }

        private static LegacyXlsWorksheetView CreateWorksheetView(ExcelSheet sheet, ExcelWorksheetViewInfo viewInfo, OfficeXmlNode sheetView, bool primary) {
            int frozenRowCount = primary ? viewInfo.FrozenRowCount : 0;
            int frozenColumnCount = primary ? viewInfo.FrozenColumnCount : 0;
            LegacyXlsSplitPaneView? splitPane = primary ? ExtractSplitPane(sheetView) : null;
            bool pageBreakPreview = sheetView.Attribute("view") == "pageBreakPreview";
            uint? zoomScale = sheetView.UInt32Attribute("zoomScale") ?? (primary ? viewInfo.ZoomScale : null);
            uint? zoomScaleNormal = sheetView.UInt32Attribute("zoomScaleNormal")
                ?? (!pageBreakPreview ? zoomScale : null)
                ?? (primary ? viewInfo.ZoomScaleNormal : null);
            return new LegacyXlsWorksheetView(
                frozenRowCount,
                frozenColumnCount,
                sheetView.BooleanAttribute("showFormulas") == true,
                sheetView.BooleanAttribute("showGridLines") ?? (primary ? viewInfo.ShowGridlines : true),
                sheetView.BooleanAttribute("showRowColHeaders") ?? (primary ? sheet.RowColumnHeadingsVisibleCore : true),
                sheetView.BooleanAttribute("showZeros") ?? (primary ? sheet.ZeroValuesVisibleCore : true),
                sheetView.BooleanAttribute("rightToLeft") ?? (primary && viewInfo.RightToLeft),
                sheetView.BooleanAttribute("defaultGridColor") ?? true,
                GetWindow2GridLineColorIndex(sheetView.BooleanAttribute("defaultGridColor") ?? true, sheetView.UInt32Attribute("colorId")),
                sheetView.BooleanAttribute("showOutlineSymbols") ?? true,
                sheetView.BooleanAttribute("tabSelected") == true,
                pageBreakPreview,
                sheetView.Attribute("view") == "pageLayout",
                IsFrozenWithoutSplit(sheetView),
                splitPane,
                zoomScale,
                zoomScaleNormal,
                GetWindow2TopLeftCell(sheetView.Attribute("topLeftCell") ?? (primary ? viewInfo.TopLeftCell : null)),
                ExtractSelections(sheetView, frozenRowCount, frozenColumnCount, splitPane));
        }

        private static LegacyXlsWindowTopLeftCell GetWindow2TopLeftCell(string? topLeftCell) {
            if (string.IsNullOrWhiteSpace(topLeftCell)) {
                return new LegacyXlsWindowTopLeftCell(0, 0);
            }

            if (!ExcelA1.TryParseCellReferenceFast(topLeftCell, out int row, out int column)) {
                throw new NotSupportedException($"Native XLS saving requires a valid worksheet top-left cell reference; this worksheet uses '{topLeftCell}'.");
            }

            if (row < 1 || row > 65536 || column < 1 || column > 256) {
                throw new NotSupportedException($"Native XLS saving supports top-left visible cells within the BIFF8 worksheet limit A1:IV65536; this worksheet uses '{topLeftCell}'.");
            }

            return new LegacyXlsWindowTopLeftCell(
                checked((ushort)(row - 1)),
                checked((ushort)(column - 1)));
        }

        private static LegacyXlsSplitPaneView? ExtractSplitPane(OfficeXmlNode sheetView) {
            OfficeXmlNode pane = sheetView.Child(ViewNamespace, "pane");
            if (pane.IsNone) {
                return null;
            }

            string? state = pane.Attribute("state");
            if (state is "frozen" or "frozenSplit") {
                return null;
            }

            ushort horizontalSplit = GetSplitPaneCoordinate(pane.DoubleAttribute("xSplit"), "horizontal split");
            ushort verticalSplit = GetSplitPaneCoordinate(pane.DoubleAttribute("ySplit"), "vertical split");
            if (horizontalSplit == 0 && verticalSplit == 0) {
                return null;
            }

            LegacyXlsWindowTopLeftCell topLeftCell = GetWindow2TopLeftCell(pane.Attribute("topLeftCell"));
            return new LegacyXlsSplitPaneView(
                horizontalSplit,
                verticalSplit,
                topLeftCell.Row,
                topLeftCell.Column,
                ToLegacyPane(pane.Attribute("activePane")));
        }

        private static ushort GetSplitPaneCoordinate(double? value, string name) {
            if (!value.HasValue || Math.Abs(value.Value) <= double.Epsilon) {
                return 0;
            }

            if (double.IsNaN(value.Value)
                || double.IsInfinity(value.Value)
                || value.Value < 0D
                || value.Value > ushort.MaxValue
                || Math.Abs(value.Value - Math.Round(value.Value)) > double.Epsilon) {
                throw new NotSupportedException($"Native XLS saving supports integral {name} pane coordinates from 0 through 65,535; this worksheet uses {value.Value}.");
            }

            return checked((ushort)Math.Round(value.Value));
        }

        private static ushort GetWindow2GridLineColorIndex(bool defaultGridColor, uint? colorId) {
            if (defaultGridColor) {
                return 64;
            }

            if (!colorId.HasValue || colorId.Value >= 64U) {
                throw new NotSupportedException("Native XLS saving requires SheetView.ColorId from 0 through 63 when DefaultGridColor is false.");
            }

            return checked((ushort)colorId.Value);
        }

        private static bool IsFrozenWithoutSplit(OfficeXmlNode sheetView) {
            OfficeXmlNode pane = sheetView.Child(ViewNamespace, "pane");
            return pane.Attribute("state") == "frozenSplit";
        }
    }
}
