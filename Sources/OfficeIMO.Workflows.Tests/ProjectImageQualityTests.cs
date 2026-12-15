using OfficeIMO.Drawing;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows.Tests;

public sealed class ProjectImageQualityTests {
    [Fact]
    public void TableOnlyViewRetainsItsContentWhenChartSelectionIsUsed() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Tasks.Add("Editable task").Duration = ProjectDuration.WorkingHours(8);
        var view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.Table }, project.CalculateSchedule());
        using var word = view.ToWord(new ProjectWordExportOptions { IncludeDataTables = false });
        using var slides = view.ToPowerPoint(new ProjectPowerPointExportOptions { IncludeDataTables = false });
        Assert.NotEmpty(word.Tables);
        Assert.Contains(slides.Slides.SelectMany(slide => slide.Shapes), shape => shape is OfficeIMO.PowerPoint.PowerPointTable);
    }

    [Fact]
    public void ImageExportEnforcesCancellationAndPixelBudget() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Tasks.Add("Task").Duration = ProjectDuration.WorkingHours(8);
        var view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.Table }, project.CalculateSchedule());
        using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => view.ToImages(cancellationToken: cancellation.Token));
        Assert.Throws<OfficeLimitExceededException>(() => view.ToImages(options: new ProjectImageExportOptions { MaxRasterPixels = 1, RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw }));
    }

    [Fact]
    public void ReportImagesDefaultTo96DpiAndKeepPageOrderWhenRenderedInParallel() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        for (int i = 0; i < 40; i++) project.Tasks.Add("Task " + i).Duration = ProjectDuration.WorkingHours(4);
        var view = project.CreateView(new ProjectViewOptions { Kind = ProjectViewKind.Table, PageHeight = OfficeLength.Points(300) }, project.CalculateSchedule());
        var sequential = view.ToImages();
        var parallel = view.ToImages(options: new ProjectImageExportOptions { MaxDegreeOfParallelism = 4 });
        Assert.True(sequential.Count > 2);
        Assert.Equal((int)Math.Ceiling(view.PageWidth.ToPoints() * 96 / 72), sequential[0].Width);
        Assert.Equal(sequential.Select(image => image.Name), parallel.Select(image => image.Name));
        Assert.Equal(sequential.Select(image => image.Bytes), parallel.Select(image => image.Bytes));
    }

    [Fact]
    public void ReportImagesUsePointDensityAndOfficeReportsContainChartsAndEditableTables() {
        using var project = ProjectDocument.Create(); project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        project.Tasks.Add("Delivery").Duration = ProjectDuration.WorkingHours(8);
        var view = project.CreateView(schedule: project.CalculateSchedule());
        var options = new ProjectImageExportOptions().Quality(OfficeImageExportQuality.Preview);
        var image = Assert.Single(view.ToImages(options: options));
        Assert.Equal((int)Math.Ceiling(view.PageWidth.ToPoints() * 96 / 72), image.Width);
        Assert.Equal(1, options.Scale);
        using var word = view.ToWord(new ProjectWordExportOptions { Images = options });
        Assert.NotEmpty(word.Images); Assert.NotEmpty(word.Tables); Assert.Empty(word.ValidateDocument());
        using var slides = view.ToPowerPoint(new ProjectPowerPointExportOptions { Images = options });
        Assert.Contains(slides.Slides.SelectMany(slide => slide.Shapes), shape => shape is OfficeIMO.PowerPoint.PowerPointImage);
        Assert.Contains(slides.Slides.SelectMany(slide => slide.Shapes), shape => shape is OfficeIMO.PowerPoint.PowerPointTable);
        Assert.Empty(slides.ValidateDocument());
        using var tables = view.ToWord(new ProjectWordExportOptions { IncludeCharts = false });
        Assert.Empty(tables.Images); Assert.NotEmpty(tables.Tables);
    }
}
