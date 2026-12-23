using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows;

public static partial class ProjectReportExtensions {
    private static WordDocument CreateWord(ProjectView view, ProjectWordExportOptions options, ICollection<OfficeDiagnostic> findings, CancellationToken cancellationToken) {
        view = view.WithCulture(options.Culture);
        var document = WordDocument.Create();
        try {
            document.PageSetup.Orientation = view.PageWidth.ToPoints() >= view.PageHeight.ToPoints() ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
            document.PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(view.PageWidth.ToPoints() * 20))) / 20D);
            document.PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(view.PageHeight.ToPoints() * 20))) / 20D);
            document.PageSetup.Margins.Left = document.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points((checked((uint)Math.Round(view.PageMargin.ToPoints() * 20))) / 20D);
            document.PageSetup.Margins.Top = document.PageSetup.Margins.Bottom = global::OfficeIMO.OfficeLength.Points((checked((int)Math.Round(view.PageMargin.ToPoints() * 20))) / 20D);
            if (options.IncludeCharts && view.Kind != ProjectViewKind.Table) AddWordCharts(document, view, options, findings, cancellationToken);
            if (!options.IncludeDataTables && view.Kind != ProjectViewKind.Table) return document;
            var title = document.AddParagraph(view.Title); title.Bold = true; title.FontSize = global::OfficeIMO.OfficeLength.Points(20); title.FontFamily = "Arial"; title.Color = OfficeIMO.OfficeColor.Parse("183047");
            foreach (var part in TableParts(view, cancellationToken)) {
                cancellationToken.ThrowIfCancellationRequested();
                var heading = document.AddParagraph(part.Title); heading.FontFamily = "Arial"; heading.FontSize = global::OfficeIMO.OfficeLength.Points(13);
                heading.Bold = true; heading.Color = OfficeIMO.OfficeColor.Parse("183047"); heading.KeepWithNext = true;
                heading.SpacingBefore = global::OfficeIMO.OfficeLength.Points(10D); heading.SpacingAfter = global::OfficeIMO.OfficeLength.Points(6D);
                var table = document.AddTable(part.Rows.Length + 1, part.Headers.Length, WordTableStyle.TableGrid);
                table.ColumnWidthsPercentage(ColumnWeights(part.Headers));
                table.StyleDetails!.BordersForAllSides(WordBorderStyle.Single, global::OfficeIMO.OfficeLength.Points(0.5), OfficeColor.Parse("#E3EAF0"));
                var tableRows = table.Rows;
                tableRows[0].RepeatHeaderRow = true;
                for (int r = 0; r < tableRows.Count; r++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    var cells = tableRows[r].Cells;
                    for (int c = 0; c < cells.Count; c++) {
                        var cell = cells[c];
                        cell.FillColor = OfficeIMO.OfficeColor.Parse(r == 0 ? "183047" : r % 2 == 1 ? "F4F7FA" : "FFFFFF");
                        cell.PaddingTop = cell.PaddingBottom = global::OfficeIMO.OfficeLength.Points(4D);
                        cell.PaddingLeft = cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(6D);
                        var paragraph = cell.Paragraphs[0];
                        paragraph.Text = r == 0 ? part.Headers[c] : part.Rows[r - 1][c]; paragraph.Bold = r == 0;
                        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(11); paragraph.FontFamily = "Arial"; paragraph.Color = OfficeIMO.OfficeColor.Parse(r == 0 ? "FFFFFF" : "183047");
                    }
                }
            }
            return document;
        } catch { document.Dispose(); throw; }
    }

    private static PowerPointDocument CreatePowerPoint(ProjectView view, ProjectPowerPointExportOptions options, ICollection<OfficeDiagnostic> findings, CancellationToken cancellationToken) {
        view = view.WithCulture(options.Culture);
        var presentation = PowerPointDocument.Create();
        try {
            if (view.PageWidth.ToPoints() > 4032 || view.PageHeight.ToPoints() > 4032) throw new ArgumentOutOfRangeException(nameof(view), "PowerPoint pages cannot exceed 56 inches.");
            presentation.SlideSize.Width= OfficeIMO.OfficeLength.Points(view.PageWidth.ToPoints()); presentation.SlideSize.Height= OfficeIMO.OfficeLength.Points(view.PageHeight.ToPoints());
            if (options.IncludeCharts && view.Kind != ProjectViewKind.Table) AddPowerPointCharts(presentation, view, options, findings, cancellationToken);
            if (!options.IncludeDataTables && view.Kind != ProjectViewKind.Table) return presentation;
            var measurement = new OfficeRasterCanvas(new OfficeRasterImage(1, 1));
            foreach (var part in TableParts(view, cancellationToken)) AddTableSlides(presentation, view, part, measurement, cancellationToken);
            return presentation;
        } catch { presentation.Dispose(); throw; }
    }

    private static ExcelDocument CreateExcel(ProjectView view, ProjectExcelExportOptions options, CancellationToken cancellationToken) {
        view = view.WithCulture(options.Culture);
        ValidateExcelGrid(view);
        var document = ExcelDocument.Create();
        try {
            var sheet = document.AddSheet("Report");
            for (int c = 0; c < view.Columns.Count; c++) sheet.Cell(1, c + 1).Value(ProjectView.ColumnTitle(view.Columns[c]));
            for (int r = 0; r < view.Rows.Count; r++) {
                cancellationToken.ThrowIfCancellationRequested();
                var row = view.Rows[r];
                for (int c = 0; c < view.Columns.Count; c++) {
                    int column = c + 1, line = r + 2;
                    switch (view.Columns[c]) {
                        case ProjectViewColumn.Uid: sheet.Cell(line, column).Value(row.Uid); break;
                        case ProjectViewColumn.Start when row.Start.HasValue: SetExcelDate(sheet, line, column, row.Start.Value); break;
                        case ProjectViewColumn.Finish when row.Finish.HasValue: SetExcelDate(sheet, line, column, row.Finish.Value); break;
                        case ProjectViewColumn.WorkHours when row.WorkHours.HasValue: sheet.Cell(line, column).Value(row.WorkHours.Value); break;
                        case ProjectViewColumn.Cost when row.Cost.HasValue: sheet.Cell(line, column).Value(row.Cost.Value); break;
                        case ProjectViewColumn.PercentComplete when row.PercentComplete.HasValue: sheet.Cell(line, column).Value(row.PercentComplete.Value); break;
                        default: sheet.Cell(line, column).Value(row.GetText(view.Columns[c])); break;
                    }
                }
            }
            FinishSheet(sheet, cancellationToken, view.Rows.Count + 1, view.Columns.Count);
            if (IsUsage(view)) {
                var usage = document.AddSheet("Work hours"); usage.Cell(1, 1).Value("UID"); usage.Cell(1, 2).Value("Name");
                for (int b = 0; b < view.Buckets.Count; b++) { usage.Cell(1, b + 3).Value(view.Buckets[b].Start); usage.Cell(1, b + 3).NumberFormat("yyyy-mm-dd"); }
                for (int r = 0; r < view.Rows.Count; r++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    usage.Cell(r + 2, 1).Value(view.Rows[r].Uid); usage.Cell(r + 2, 2).Value(view.Rows[r].Name);
                    for (int b = 0; b < view.Buckets.Count; b++) usage.Cell(r + 2, b + 3).Value(view.Rows[r].BucketWorkHours[b]);
                }
                FinishSheet(usage, cancellationToken, view.Rows.Count + 1, view.Buckets.Count + 2, 2); usage.View.Freeze(1, 2);
            }
            AddExcelSupplementalTables(document, view, cancellationToken);
            foreach (var reportSheet in document.Sheets) {
                reportSheet.PageSetup.Header.Left.Text = view.Title.Replace("&", "&&"); reportSheet.PageSetup.Header.Right.Text = "&A"; reportSheet.PageSetup.Footer.Right.Text = "Page &P of &N";
            }
            return document;
        } catch { document.Dispose(); throw; }
    }

}
