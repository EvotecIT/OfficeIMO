using OfficeIMO.Drawing;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows.Tests;

public sealed class ProjectImageQualityTests {
    [Fact]
    public void TableOnlyViewRetainsItsContentWhenChartSelectionIsUsed() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Tasks.Add("Editable task").Duration = ProjectDuration.WorkingHours(8);
        var view = project.CreateView(project.CalculateSchedule(), options: new ProjectViewOptions { Kind = ProjectViewKind.Table });
        var options = new ProjectOfficeReportOptions { IncludeDataTables = false };
        using var word = ProjectReportWorkflow.CreateWord(view, options);
        using var slides = ProjectReportWorkflow.CreatePowerPoint(view, options);
        Assert.NotEmpty(word.Tables);
        Assert.Contains(slides.Slides.SelectMany(slide => slide.Shapes), shape => shape is OfficeIMO.PowerPoint.PowerPointTable);
    }

    [Fact]
    public void ImageExportEnforcesCancellationAndPixelBudget() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Tasks.Add("Task").Duration = ProjectDuration.WorkingHours(8);
        var view = project.CreateView(project.CalculateSchedule(), options: new ProjectViewOptions { Kind = ProjectViewKind.Table });
        using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => ProjectReportWorkflow.ToImages(view, cancellationToken: cancellation.Token));
        Assert.Throws<OfficeImageExportLimitException>(() => ProjectReportWorkflow.ToImages(view, options: new ProjectImageExportOptions { MaxRasterPixels = 1, RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw }));
    }

    [Fact]
    public void ReportImagesDefaultTo96DpiAndKeepPageOrderWhenRenderedInParallel() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        for (int i = 0; i < 40; i++) project.Tasks.Add("Task " + i).Duration = ProjectDuration.WorkingHours(4);
        var view = project.CreateView(project.CalculateSchedule(), options: new ProjectViewOptions { Kind = ProjectViewKind.Table, PageHeight = 300 });
        var sequential = ProjectReportWorkflow.ToImages(view);
        var parallel = ProjectReportWorkflow.ToImages(view, options: new ProjectImageExportOptions { MaxDegreeOfParallelism = 4 });
        Assert.True(sequential.Count > 2);
        Assert.Equal((int)Math.Ceiling(view.PageWidth * 96 / 72), sequential[0].Width);
        Assert.Equal(sequential.Select(image => image.Name), parallel.Select(image => image.Name));
        Assert.Equal(sequential.Select(image => image.Bytes), parallel.Select(image => image.Bytes));
    }

    [Fact]
    public void ReportImagesUsePointDensityAndOfficeReportsContainChartsAndEditableTables() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Tasks.Add("Delivery").Duration = ProjectDuration.WorkingHours(8);
        var view = project.CreateView(project.CalculateSchedule());
        var options = new ProjectImageExportOptions().UseQuality(OfficeImageExportQuality.Preview);
        var image = Assert.Single(ProjectReportWorkflow.ToImages(view, options: options));
        Assert.Equal((int)Math.Ceiling(view.PageWidth * 96 / 72), image.Width);
        Assert.Equal(1, options.Scale);
        using var word = ProjectReportWorkflow.CreateWord(view, new ProjectOfficeReportOptions { Images = options });
        Assert.NotEmpty(word.Images); Assert.NotEmpty(word.Tables); Assert.Empty(word.ValidateDocument());
        using var slides = ProjectReportWorkflow.CreatePowerPoint(view, new ProjectOfficeReportOptions { Images = options });
        Assert.Contains(slides.Slides.SelectMany(slide => slide.Shapes), shape => shape is OfficeIMO.PowerPoint.PowerPointImage);
        Assert.Contains(slides.Slides.SelectMany(slide => slide.Shapes), shape => shape is OfficeIMO.PowerPoint.PowerPointTable);
        Assert.Empty(slides.ValidateDocument());
        using var tables = ProjectReportWorkflow.CreateWord(view, new ProjectOfficeReportOptions { IncludeCharts = false });
        Assert.Empty(tables.Images); Assert.NotEmpty(tables.Tables);
    }
}
