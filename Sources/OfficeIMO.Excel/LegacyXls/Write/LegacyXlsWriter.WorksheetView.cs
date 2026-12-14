using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static partial class LegacyXlsWriter {
        private static IReadOnlyList<LegacyXlsWorksheetView> CreateWorksheetViews(ExcelSheet sheet, ExcelWorksheetViewInfo viewInfo, OfficeXmlNode sheetViews) {
            // A save that leaves out view modes keeps the first view; one that leaves out panes writes the views without them.
            bool firstViewOnly = Omits(sheet, LegacyXlsWritePreflight.Codes.View);
            bool withoutPanes = Omits(sheet, LegacyXlsWritePreflight.Codes.Pane);
            var views = new List<LegacyXlsWorksheetView>();
            foreach (OfficeXmlNode view in sheetViews.Children(ViewNamespace, "sheetView")) {
                views.Add(CreateWorksheetView(sheet, viewInfo, view, primary: views.Count == 0, withoutPanes));
                if (firstViewOnly) break;
            }

            if (views.Count == 0) {
                views.Add(CreateWorksheetView(sheet, viewInfo, default, primary: true, withoutPanes));
            }
            return views;
        }

        private static LegacyXlsWorksheetView CreateWorksheetView(ExcelSheet sheet, ExcelWorksheetViewInfo viewInfo, OfficeXmlNode sheetView, bool primary, bool withoutPanes) {
            bool panes = primary && !withoutPanes;
            int frozenRowCount = panes ? viewInfo.FrozenRowCount : 0;
            int frozenColumnCount = panes ? viewInfo.FrozenColumnCount : 0;
            LegacyXlsSplitPaneView? splitPane = panes ? ExtractSplitPane(sheet, sheetView) : null;
            bool pageBreakPreview = sheetView.Attribute("view") == "pageBreakPreview";
            uint? zoomScale = Window2Zoom(sheet, sheetView.UInt32Attribute("zoomScale") ?? (primary ? viewInfo.ZoomScale : null), "ZoomScale");
            uint? zoomScaleNormal = Window2Zoom(sheet, sheetView.UInt32Attribute("zoomScaleNormal")
                ?? (!pageBreakPreview ? zoomScale : null)
                ?? (primary ? viewInfo.ZoomScaleNormal : null), "ZoomScaleNormal");
            return new LegacyXlsWorksheetView(
                frozenRowCount,
                frozenColumnCount,
                sheetView.BooleanAttribute("showFormulas") == true,
                sheetView.BooleanAttribute("showGridLines") ?? (primary ? viewInfo.ShowGridlines : true),
                sheetView.BooleanAttribute("showRowColHeaders") ?? (primary ? sheet.RowColumnHeadingsVisibleCore : true),
                sheetView.BooleanAttribute("showZeros") ?? (primary ? sheet.ZeroValuesVisibleCore : true),
                sheetView.BooleanAttribute("rightToLeft") ?? (primary && viewInfo.RightToLeft),
                sheetView.BooleanAttribute("defaultGridColor") ?? true,
                GetWindow2GridLineColorIndex(sheet, sheetView.BooleanAttribute("defaultGridColor") ?? true, sheetView.UInt32Attribute("colorId")),
                sheetView.BooleanAttribute("showOutlineSymbols") ?? true,
                sheetView.BooleanAttribute("tabSelected") == true,
                pageBreakPreview,
                sheetView.Attribute("view") == "pageLayout",
                !withoutPanes && IsFrozenWithoutSplit(sheetView),
                splitPane,
                zoomScale,
                zoomScaleNormal,
                GetWindow2TopLeftCell(sheet, sheetView.Attribute("topLeftCell") ?? (primary ? viewInfo.TopLeftCell : null)),
                ExtractSelections(sheetView, frozenRowCount, frozenColumnCount, splitPane));
        }

        /// <summary>A zoom BIFF8 can hold, or none: the view then opens at the default zoom.</summary>
        private static uint? Window2Zoom(ExcelSheet sheet, uint? zoomScale, string name) {
            if (!zoomScale.HasValue || zoomScale.Value is >= 10U and <= 400U) return zoomScale;
            OmitOrRefuse(LegacyXlsWritePreflight.Codes.View, sheet,
                $"Native XLS saving supports {name} from 10 through 400 percent; this worksheet uses {zoomScale.Value} percent.");
            return null;
        }

        private static LegacyXlsWindowTopLeftCell GetWindow2TopLeftCell(ExcelSheet sheet, string? topLeftCell) {
            if (string.IsNullOrWhiteSpace(topLeftCell)) {
                return new LegacyXlsWindowTopLeftCell(0, 0);
            }

            if (!ExcelA1.TryParseCellReferenceFast(topLeftCell, out int row, out int column)) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.View, sheet, $"Native XLS saving requires a valid worksheet top-left cell reference; this worksheet uses '{topLeftCell}'.");
                return new LegacyXlsWindowTopLeftCell(0, 0);
            }

            if (row < 1 || row > 65536 || column < 1 || column > 256) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.View, sheet, $"Native XLS saving supports top-left visible cells within the BIFF8 worksheet limit A1:IV65536; this worksheet uses '{topLeftCell}'.");
                return new LegacyXlsWindowTopLeftCell(0, 0);
            }

            return new LegacyXlsWindowTopLeftCell(
                checked((ushort)(row - 1)),
                checked((ushort)(column - 1)));
        }

        private static LegacyXlsSplitPaneView? ExtractSplitPane(ExcelSheet sheet, OfficeXmlNode sheetView) {
            OfficeXmlNode pane = sheetView.Child(ViewNamespace, "pane");
            if (pane.IsNone) {
                return null;
            }

            string? state = pane.Attribute("state");
            if (state is "frozen" or "frozenSplit") {
                return null;
            }

            if (!TryGetSplitPaneCoordinate(sheet, pane.DoubleAttribute("xSplit"), "horizontal split", out ushort horizontalSplit)
                || !TryGetSplitPaneCoordinate(sheet, pane.DoubleAttribute("ySplit"), "vertical split", out ushort verticalSplit)
                || horizontalSplit == 0 && verticalSplit == 0) {
                return null;
            }

            LegacyXlsWindowTopLeftCell topLeftCell = GetWindow2TopLeftCell(sheet, pane.Attribute("topLeftCell"));
            return new LegacyXlsSplitPaneView(
                horizontalSplit,
                verticalSplit,
                topLeftCell.Row,
                topLeftCell.Column,
                ToLegacyPane(pane.Attribute("activePane")));
        }

        private static bool TryGetSplitPaneCoordinate(ExcelSheet sheet, double? value, string name, out ushort coordinate) {
            coordinate = 0;
            if (!value.HasValue || Math.Abs(value.Value) <= double.Epsilon) {
                return true;
            }

            if (double.IsNaN(value.Value)
                || double.IsInfinity(value.Value)
                || value.Value < 0D
                || value.Value > ushort.MaxValue
                || Math.Abs(value.Value - Math.Round(value.Value)) > double.Epsilon) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.Pane, sheet, $"Native XLS saving supports integral {name} pane coordinates from 0 through 65,535; this worksheet uses {value.Value}.");
                return false;
            }

            coordinate = checked((ushort)Math.Round(value.Value));
            return true;
        }

        private static ushort GetWindow2GridLineColorIndex(ExcelSheet sheet, bool defaultGridColor, uint? colorId) {
            if (defaultGridColor) {
                return 64;
            }

            if (!colorId.HasValue || colorId.Value >= 64U) {
                OmitOrRefuse(LegacyXlsWritePreflight.Codes.View, sheet, "Native XLS saving requires SheetView.ColorId from 0 through 63 when DefaultGridColor is false.");
                return 64;
            }

            return checked((ushort)colorId.Value);
        }

        private static bool IsFrozenWithoutSplit(OfficeXmlNode sheetView) {
            OfficeXmlNode pane = sheetView.Child(ViewNamespace, "pane");
            return pane.Attribute("state") == "frozenSplit";
        }
    }
}
