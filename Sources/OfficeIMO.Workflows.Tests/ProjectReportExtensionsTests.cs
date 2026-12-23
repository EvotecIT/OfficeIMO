using System.Text;
using OfficeIMO.Csv;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows.Tests;

public sealed class ProjectReportExtensionsTests {
    [Fact]
    public void WideUsagePrintsAtFullScaleWithRepeatedIdentityColumns() {
        using var project = Create(1); project.Tasks[0].Duration = ProjectDuration.WorkingDays(10);
        var schedule = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        var view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.TaskUsage, Timescale = ProjectViewTimescale.Day }, schedule);
        using var workbook = view.ToExcel();
        using var saved = ExcelDocument.Load(new MemoryStream(workbook.ToBytes()));
        var usage = saved.Sheets.Single(sheet => sheet.Name == "Work hours");
        Assert.Equal(100U, usage.PageSetup.Scale); Assert.Null(usage.PageSetup.FitToWidth);
        Assert.Equal(OfficePageOrientation.Landscape, usage.PageSetup.Orientation);
        Assert.Equal(1, usage.PageSetup.PrintTitles.FirstRow); Assert.Equal(1, usage.PageSetup.PrintTitles.FirstColumn); Assert.Equal(2, usage.PageSetup.PrintTitles.LastColumn);
        Assert.Equal(OfficePageOrientation.Portrait, saved.Sheets.Single(sheet => sheet.Name == "Report").PageSetup.Orientation);
        Assert.Empty(saved.ValidateDocument());
    }

    [Fact]
    public void UsageExportRejectsBucketsBeyondTheExcelColumnLimit() {
        using var project = Create(1);
        var schedule = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        var start = project.Settings.StartDate!.Value.Date;
        var view = project.CreateView(new ProjectViewOptions {
            Kind = ProjectViewKind.TaskUsage, Timescale = ProjectViewTimescale.Day,
            Start = start, Finish = start.AddDays(ExcelA1.MaxColumns - 1),
            MaxBuckets = ExcelA1.MaxColumns, MaxCells = ExcelA1.MaxColumns
        }, schedule);
        Assert.Equal(ExcelA1.MaxColumns - 1, view.Buckets.Count);
        Assert.Throws<InvalidOperationException>(() => view.ToExcel());
    }

    [Fact]
    public void MappedTableExportRejectsRowsBeyondTheExcelWorksheetLimit() {
        var error = Assert.Throws<InvalidOperationException>(() =>
            ProjectTableExtensions.ValidateExcelGrid(ExcelA1.MaxRows, 1, "Tasks"));
        Assert.Contains("row worksheet limit", error.Message, StringComparison.Ordinal);
        ProjectTableExtensions.ValidateExcelGrid(ExcelA1.MaxRows - 1, ExcelA1.MaxColumns, "Tasks");
    }

    [Fact]
    public void EditablePresentationPaginatesLongLabelsWithoutLosingRows() {
        using var project = Create(40);
        project.Tasks[0].Name = "Long task label with implementation, verification and documented handover for the shared service";
        var view = project.CreateView(new ProjectViewOptions {
            Kind = ProjectViewKind.Table, Columns = new[] { ProjectViewColumn.Uid, ProjectViewColumn.Name }, PageHeight = OfficeLength.Points(400)
        }, project.CalculateSchedule());
        using var report = view.ToPowerPoint();
        using var copy = PowerPointDocument.Load(new MemoryStream(report.ToBytes()));
        var tables = copy.Slides.SelectMany(s => s.Shapes.OfType<PowerPointTable>()).ToArray();
        Assert.True(tables.Length > 3);
        var names = tables.SelectMany(t => t.Rows.Skip(1)).Select(r => r.Cells[1].Text).ToArray();
        // Main report rows and supplemental status rows both retain every full name.
        foreach (var task in project.Tasks) Assert.Equal(2, names.Count(n => n == task.Name));
        Assert.All(tables, table => Assert.True(table.Top.ToPoints() + table.Height.ToPoints() <= view.PageHeight.ToPoints() - view.PageMargin.ToPoints()));
        Assert.Empty(copy.ValidateDocument());
    }

    [Fact]
    public void ExcelIntegralDecimalScaleIsNormalizedBeforeIdentityImport() {
        using var workbook = ExcelDocument.Create(); var sheet = workbook.AddSheet("Tasks");
        sheet.Cell(1, 1).Value("Uid"); sheet.Cell(1, 2).Value("Name");
        sheet.Cell(2, 1).Value(1.0m); sheet.Cell(2, 2).Value("Task");
        Assert.True(sheet.TryGetCellValueSnapshot(2, 1, out var raw)); Assert.Equal("1.0", raw!.RawValue);
        var table = sheet.ToProjectTable();
        var mapped = new ProjectMappedTable(ProjectDataKind.Tasks, table, new[] { ProjectDataField.Uid, ProjectDataField.Name }.Select(f => new ProjectDataColumn(f, f.ToString())));
        using var project = ProjectDocument.ImportTables(new[] { mapped }).Document;
        Assert.Equal(1, project.Tasks[0].Uid);
    }

    [Theory]
    [InlineData(1.0, "1")]
    [InlineData(1.25, "1.25")]
    [InlineData(1e-28, "0.0000000000000000000000000001")]
    public void NativeExcelNumbersNormalizeWithoutLosingPrecision(double number, string expected) {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Tasks");
        sheet.Cell(1, 1).Value("Uid"); sheet.Cell(1, 2).Value("Name");
        sheet.Cell(2, 1).Value(number); sheet.Cell(2, 2).Value("Task");
        var table = sheet.ToProjectTable();
        Assert.Equal(expected, table.Rows[0][0]);
        var mapped = new ProjectMappedTable(ProjectDataKind.Tasks, table, new[] { ProjectDataField.Uid, ProjectDataField.Name }.Select(f => new ProjectDataColumn(f, f.ToString())));
        if (number == 1) { using var project = ProjectDocument.ImportTables(new[] { mapped }).Document; Assert.Equal(1, project.Tasks[0].Uid); }
        else Assert.Throws<InvalidDataException>(() => ProjectDocument.ImportTables(new[] { mapped }));
    }

    [Theory]
    [InlineData(1e-29)]
    [InlineData(-1e-29)]
    public void NativeExcelNumbersRejectDecimalUnderflow(double number) {
        using var workbook = ExcelDocument.Create(); var sheet = workbook.AddSheet("Data");
        sheet.Cell(1, 1).Value("Cost"); sheet.Cell(2, 1).Value(number);
        Assert.Throws<InvalidDataException>(() => sheet.ToProjectTable());
    }

    [Fact]
    public void ReportsProduceReadablePdfAndEditableOfficePackages() {
        using var project = Create(18);
        var schedule = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true }); schedule.Report.ThrowIfErrors();
        var view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.TaskUsage }, schedule);
        using var pdf = view.ToPdf();
        Assert.Equal(view.Render().Count, PdfDocument.Load(pdf.ToBytes()).Read().PageCount);
        string html = view.ToHtml();
        Assert.Contains("<svg", html); Assert.Contains("<table", html); Assert.Contains("&lt;unsafe&gt;", html);
        using var word = view.ToWord();
        Assert.Empty(word.ValidateDocument());
        using var wordCopy = WordDocument.Load(new MemoryStream(word.ToBytes()));
        Assert.True(wordCopy.Tables.Count > 1);
        Assert.Contains(wordCopy.Tables.SelectMany(t => t.Rows).SelectMany(r => r.Cells).SelectMany(c => c.Paragraphs), p => p.Text.Contains("Task 0"));
        using var presentation = view.ToPowerPoint();
        Assert.Empty(presentation.ValidateDocument());
        using var presentationCopy = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        Assert.True(presentationCopy.Slides.Count > 1);
        Assert.All(presentationCopy.Slides, slide => Assert.Single(slide.Shapes, shape => shape is PowerPointTable || shape is PowerPointImage));
        using var workbook = view.ToExcel();
        using var workbookCopy = ExcelDocument.Load(new MemoryStream(workbook.ToBytes()));
        Assert.Empty(workbookCopy.ValidateDocument());
        var usage = workbookCopy.Sheets.Single(s => s.Name == "Work hours");
        Assert.True(usage.TryGetCellValueSnapshot(2, 3, out var value));
        Assert.Equal(ExcelCellValueKind.Number, value!.Kind); Assert.Equal(8m, decimal.Parse(value.RawValue, System.Globalization.CultureInfo.InvariantCulture));
    }

    [Fact]
    public void ReportsWriteDatesAndHoursWithTheChosenCulture() {
        using var project = Create(2);
        project.Tasks[0].Duration = ProjectDuration.WorkingMinutes(90);
        var view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.TaskUsage },
            project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true }));
        var german = System.Globalization.CultureInfo.GetCultureInfo("de-DE");

        string html = view.ToHtml(), localizedHtml = view.ToHtml(new ProjectHtmlExportOptions { Culture = german });
        Assert.Contains("<td>1.5</td>", html); Assert.Contains("2026-10-05", html);
        Assert.Contains("<td>1,5</td>", localizedHtml); Assert.Contains("05.10.2026", localizedHtml); Assert.DoesNotContain("2026-10-05", localizedHtml);

        using var word = view.ToWord(new ProjectWordExportOptions { Culture = german });
        using var wordCopy = WordDocument.Load(new MemoryStream(word.ToBytes()));
        Assert.Contains(wordCopy.Tables.SelectMany(t => t.Rows).SelectMany(r => r.Cells).SelectMany(c => c.Paragraphs), p => p.Text == "1,5");
        using var presentation = view.ToPowerPoint(new ProjectPowerPointExportOptions { Culture = german });
        Assert.Contains(presentation.Slides.SelectMany(s => s.Shapes.OfType<PowerPointTable>()).SelectMany(t => t.Rows).SelectMany(r => r.Cells), c => c.Text == "1,5");

        using var pdf = view.ToPdf(new ProjectPdfExportOptions { Culture = german });
        Assert.Contains("05.10.2026", PdfDocument.Load(pdf.ToBytes()).Read().Text);
        string svg = Encoding.UTF8.GetString(view.ToImages(new ProjectImageExportOptions { Format = OfficeImageExportFormat.Svg, Culture = german })[0].Bytes);
        Assert.NotEqual(Encoding.UTF8.GetString(view.ToImages(new ProjectImageExportOptions { Format = OfficeImageExportFormat.Svg })[0].Bytes), svg);
    }

    [Fact]
    public void CsvAndExcelTransportKeepLiteralTextAndMappedIdentities() {
        using var project = Create(1);
        project.Tasks[0].Name = "=1+1, \"quoted\"\nZażółć";
        var export = project.ExportTables();
        var taskTable = export.Tables.Single(t => t.Kind == ProjectDataKind.Tasks);
        var csv = taskTable.Table.ToCsv();
        using var csvStream = new MemoryStream(); csv.Save(csvStream); csvStream.Position = 0;
        var csvRead = CsvDocument.Load(csvStream).ToProjectTable();
        Assert.Equal(project.Tasks[0].Name, csvRead.Rows[0][1]);
        using var workbook = export.ToExcel();
        using var reloaded = ExcelDocument.Load(new MemoryStream(workbook.ToBytes()));
        Assert.Empty(reloaded.ValidateDocument());
        var mapped = export.Tables.Select(table => new ProjectMappedTable(table.Kind,
            reloaded.Sheets.Single(s => s.Name == table.Kind.ToString()).ToProjectTable(), table.Columns)).ToArray();
        var imported = ProjectDocument.ImportTables(mapped, new ProjectDataImportOptions { Start = project.Settings.StartDate, CalendarUid = project.Calendar!.Uid });
        using var result = imported.Document;
        Assert.Equal(project.Tasks[0].Name, result.Tasks.GetByUid(project.Tasks[0].Uid).Name);
        Assert.Empty(reloaded.Sheets.Single(s => s.Name == "Tasks").GetFormulaCells());
    }

    [Fact]
    public void RasterAndCancellationUseTheSharedRendererContract() {
        using var project = Create(1);
        var view = project.CreateView(schedule: project.CalculateSchedule());
        byte[] png = view.ToImages().Single().Bytes;
        Assert.Equal(new byte[] { 137, 80, 78, 71 }, png.Take(4));
        using var cancel = new CancellationTokenSource(); cancel.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => view.ToImages(cancellationToken: cancel.Token));
    }

    [Fact]
    public void EveryReportFormatSavesToAPathAndHonoursTheFileConflictPolicy() {
        using var project = Create(1);
        var view = project.CreateView();
        string folder = Path.Combine(Path.GetTempPath(), "project-reports-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            const OfficeFileConflictPolicy fail = OfficeFileConflictPolicy.Fail;
            var saves = new Dictionary<string, Func<string, OfficeConversionReport>> {
                ["plan.pdf"] = path => view.SaveAsPdf(path, new ProjectPdfExportOptions { FileConflict = fail }),
                ["plan.html"] = path => view.SaveAsHtml(path, new ProjectHtmlExportOptions { FileConflict = fail }),
                ["plan.docx"] = path => view.SaveAsWord(path, new ProjectWordExportOptions { FileConflict = fail }),
                ["plan.pptx"] = path => view.SaveAsPowerPoint(path, new ProjectPowerPointExportOptions { FileConflict = fail }),
                ["plan.xlsx"] = path => view.SaveAsExcel(path, new ProjectExcelExportOptions { FileConflict = fail })
            };
            foreach (var save in saves) {
                string path = Path.Combine(folder, save.Key);
                Assert.Equal("Project", save.Value(path).Source);
                byte[] written = File.ReadAllBytes(path);
                Assert.NotEmpty(written);
                Exception? conflict = Record.Exception(() => save.Value(path));
                Assert.IsType<IOException>(conflict is OfficeConversionException ? conflict.InnerException : conflict);
                Assert.Equal(written, File.ReadAllBytes(path));
            }
        } finally { Directory.Delete(folder, true); }
    }

    [Fact]
    public void ReducedChartPicturesFollowTheLossPolicyOfTheReport() {
        using var project = Create(1);
        var view = project.CreateView(schedule: project.CalculateSchedule());
        var options = new ProjectWordExportOptions();
        options.Images.MaxRasterPixels = 10_000;
        var slideOptions = new ProjectPowerPointExportOptions { Images = options.Images };
        using (view.ToWord(options, out var word)) Assert.Contains(word.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Approximation);
        using (view.ToPowerPoint(slideOptions, out var slides)) Assert.Contains(slides.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Approximation);
        options.LossPolicy = slideOptions.LossPolicy = OfficeLossPolicy.Fail;
        Assert.ThrowsAny<OfficeConversionException>(() => view.ToWord(options));
        Assert.ThrowsAny<OfficeConversionException>(() => view.ToPowerPoint(slideOptions));
    }

    [Fact]
    public void HtmlTextHonoursTheOutputLimitAndWritesStopWhenCancelled() {
        using var project = Create(1);
        var view = project.CreateView();
        Assert.Throws<OfficeConversionException>(() => view.ToHtml(new ProjectHtmlExportOptions { MaxOutputBytes = 1 }));
        using var cancel = new CancellationTokenSource();
        using var stream = new CancellingStream(cancel);
        Assert.ThrowsAny<OperationCanceledException>(() => view.SaveAsHtml(stream, cancellationToken: cancel.Token));
    }

    [Fact]
    public void PdfReportsCheckWriterSettingsButNotThePageGeometryTheyReplace() {
        var options = new ProjectPdfExportOptions();
        options.PdfOptions.PageWidth = OfficeLength.Zero;
        options.Validate();
        using var project = Create(1);
        using (var pdf = project.CreateView().ToPdf(options)) Assert.NotEmpty(pdf.ToBytes());
        options.PdfOptions.DefaultFontSize = OfficeLength.Zero;
        Assert.ThrowsAny<ArgumentException>(options.Validate);
    }

    [Fact]
    public void NetworkPdfNeedsNoExtraFonts() {
        using var project = Create(2);
        project.Dependencies.Add(project.Tasks[0], project.Tasks[1]);
        ProjectView view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.Network }, project.CalculateSchedule());
        var options = new ProjectPdfExportOptions();
        options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding = false;
        using PdfDocument pdf = view.ToPdf(options);
        Assert.NotEmpty(pdf.ToBytes());
    }

    private sealed class CancellingStream(CancellationTokenSource source) : MemoryStream {
        // Saves to a stream that can seek finish once they start.
        public override bool CanSeek => false;
        public override void Write(byte[] buffer, int offset, int count) { base.Write(buffer, offset, count); source.Cancel(); }
    }

    private static ProjectDocument Create(int count) {
        var project = ProjectDocument.Create(); project.Name = "Report <unsafe>";
        project.Calendar = project.Calendars.AddStandardWorkingWeek(); project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        var resource = project.Resources.AddWork("Engineer");
        for (int i = 0; i < count; i++) {
            var task = project.Tasks.Add("Task " + i); task.Duration = ProjectDuration.WorkingMinutes(480);
            project.Assignments.Add(task, resource);
        }
        return project;
    }
}
