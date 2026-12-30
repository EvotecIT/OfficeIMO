# Excel-authored embedded chart oracles

Desktop Excel created `WorkshopCharts.xls`. The same application reopened the saved BIFF8 file read-only and saved `WorkshopCharts.xlsx`. Both contain original workshop data on seven worksheets. `provenance.json` records the Office version, executable build, and SHA-256 of both files.

The regression test compares editable chart parts for clustered column and bar, line, pie, XY scatter, area, and a column-plus-line combination on a secondary axis. It checks linked series references, titles, plot types, axis groups, within-cell placement, hidden and empty-cell plotting, and selected formatting including legend placement, manual value-axis scale, RGB fill, and line and marker visibility.

Excel also saved `WorkshopChartLimits.xls`, with a bubble chart and a scatter chart on a logarithmic value axis. The test checks that both are read with their bubble sizes and logarithmic scale.

`WorkshopChartDetails.xls` has a sheet each for a trendline, error bars, a data table, a point label, a date axis, 3-D columns, a 3-D pie and a pie of pie. OfficeIMO made the workbook as .xlsx and Excel saved it as .xls. The test checks that every detail is read, with the exact line colors Excel keeps next to the older color table.

Set `OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION=1` and run `Build/New-DesktopChartOracle.ps1` with a new output directory to reproduce the files. The checked-in tests run without starting Excel.
