using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Printable width of a Letter page with Excel's default 0.7 inch side margins, in points.</summary>
        private const double PortraitPrintableWidthPoints = (8.5D - 1.4D) * 72D;

        /// <summary>Printable width of a landscape Letter page with the default side margins, in points.</summary>
        private const double LandscapePrintableWidthPoints = (11D - 1.4D) * 72D;

        /// <summary>
        /// Gives a sheet that holds a table print settings a reader expects: the header row
        /// repeats on every page, a table wider than a portrait page prints in landscape, and
        /// one wider than a landscape page is fitted to the page width. Settings the caller
        /// chose are never changed; defaults applied here are refreshed when columns are fitted.
        /// </summary>
        private void ApplyTablePrintDefaults(int headerRow) {
            ExcelPrintTitles titles = ReadPrintTitles();
            bool ownsDefaults = Persistence.OwnsTablePrintDefaults;
            if (!ownsDefaults && HasAuthoredPageSetup()) return;
            if (!titles.HasRows && headerRow > 0) {
                _excelDocument.SetPrintTitlesCore(this, headerRow, headerRow, null, null, save: false);
            }

            ApplyTableOrientationDefaults();
            Persistence.OwnsTablePrintDefaults = true;
        }

        /// <summary>Re-evaluates orientation and fit after column widths change.</summary>
        private void RefreshTablePrintDefaults() {
            if (!Persistence.OwnsTablePrintDefaults) return;
            ApplyTableOrientationDefaults();
            Persistence.OwnsTablePrintDefaults = true;
        }

        private void ApplyTableOrientationDefaults() {
            double width = MeasureTableColumnsWidthPoints();
            if (width <= 0D) return;
            bool landscape = width > PortraitPrintableWidthPoints;
            bool fit = width > LandscapePrintableWidthPoints;
            // A table that fits a portrait page needs no page setup unless an earlier
            // default has to be undone.
            if (!landscape && !Persistence.OwnsTablePrintDefaults) return;
            SetOrientationCore(landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait);
            if (fit) {
                SetPageSetupCore(fitToWidth: 1U, fitToHeight: 0U);
            } else {
                SetPageSetupAndClearStaleFit();
            }
        }

        private bool HasAuthoredPageSetup() {
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                OfficeXmlNode pageSetup = worksheet.Child(spreadsheet, "pageSetup");
                if (pageSetup.IsNone) return false;
                return pageSetup.Attribute("orientation") != null || pageSetup.Attribute("fitToWidth") != null
                    || pageSetup.Attribute("fitToHeight") != null || pageSetup.Attribute("scale") != null
                    || ReadLayoutBoolean(worksheet.Child(spreadsheet, "sheetPr").Child(spreadsheet, "pageSetUpPr"), "fitToPage");
            });
        }

        private int MeasureTableLastColumn() {
            int lastColumn = 0;
            foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                if (part.Root.Attribute("ref") is string reference &&
                    ExcelA1.TryParseRange(reference, out _, out _, out _, out int tableLastColumn)) {
                    lastColumn = Math.Max(lastColumn, tableLastColumn);
                }
            }
            return lastColumn;
        }

        private double MeasureTableColumnsWidthPoints() {
            int lastColumn = GetCurrentTableLayout()?.LastColumn ?? MeasureTableLastColumn();

            if (lastColumn == 0) return 0D;
            IReadOnlyList<ExcelColumnInfo> columns = _excelDocument.HasPendingDirectCellValues
                ? GetColumnDefinitionsCore(CancellationToken.None)
                : GetColumnDefinitions();
            double defaultWidth = DefaultColumnWidth is ExcelColumnWidth configured && configured.ToCharacters(this) > 0D ? configured.ToCharacters(this) : 8.43D;
            double width = 0D;
            for (int column = 1; column <= lastColumn; column++) {
                double characters = defaultWidth;
                bool hidden = false;
                for (int index = columns.Count - 1; index >= 0; index--) {
                    ExcelColumnInfo definition = columns[index];
                    if (column < definition.StartIndex || column > definition.EndIndex) continue;
                    hidden = definition.Hidden;
                    if (definition.Width is ExcelColumnWidth custom && custom.ToCharacters(this) > 0D) characters = custom.ToCharacters(this);
                    break;
                }

                // Calibri 11 has a seven pixel digit; a pixel is 0.75 pt.
                if (!hidden) width += Math.Truncate(characters * 7D + 0.5D) * 0.75D;
            }

            return width;
        }
    }
}
