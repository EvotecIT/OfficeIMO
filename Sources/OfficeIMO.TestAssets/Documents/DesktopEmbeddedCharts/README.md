# Excel-authored embedded chart oracles

Desktop Excel created `WorkshopCharts.xls`. The same application reopened the saved BIFF8 file read-only and saved `WorkshopCharts.xlsx`. Both contain original workshop data on seven worksheets. `provenance.json` records the Office version, executable build, and SHA-256 of both files.

The regression test compares editable chart parts for clustered column and bar, line, pie, XY scatter, area, and a column-plus-line combination on a secondary axis. It checks linked series references, titles, legend placement, plot types, axis groups, and selected formatting including manual value-axis scale, RGB fill, and line and marker visibility.

Set `OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION=1` and run `Build/New-DesktopChartOracle.ps1` with a new output directory to reproduce the pair. The checked-in test uses both files without starting Excel.
