# Notebooks

Open work for Jupyter notebooks and notebook imports. The [Jupyter support matrix](../../Sources/OfficeIMO.Jupyter/SUPPORT.md) and the [import guide](../../Sources/OfficeIMO.Jupyter.Import/README.md) describe current formats.

## Saved charts and widgets

- **Plotly and WebGL**: Draw subplots that mix axes and scenes, further WebGL traces, camera rotation and more map projections in static output.
- **Vega-Lite and Bokeh**: Draw Vega-Lite layers and facets, and saved Bokeh charts.
- **Widgets**: Show more standalone widget types in offline HTML, checked with notebooks saved by the original tools.

## Document exports

- **Code colors**: Color code cells by language in HTML, PDF and Word, as Jupyter does.
- **Links inside a notebook**: Keep named anchors from HTML in Markdown cells, so that a table of contents still jumps to its sections.

## Import

- **Publishing notebooks**: Let callers supply static files for offline Quarto, MyST and R Markdown imports, and support native publisher directives, cached results and richer saved layouts.
- **Kaggle and Databricks**: Repeat the import checks with notebooks exported directly from the current hosted services. Today's checks use a fixed set of public files.

## Browser

- **Large notebooks on phones**: Measure opening time and memory for large notebooks in browsers on typical phones.
