using OfficeIMO.Drawing;
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Creates a release timeline and a PowerPoint report with charts and editable data.</summary>
internal static class ProjectMilestoneTimeline {
    internal static void Create(string folder) {
        using var project = ProjectDocument.Create();
        project.Name = "Autumn release / milestone timeline";
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
        string[] names = { "Prepare the pilot", "Pilot ready", "Run the pilot", "Pilot accepted", "Roll out the service", "Service handover" };
        var tasks = names.Select((name, index) => {
            var task = project.Tasks.Add(name);
            task.Duration = ProjectDuration.WorkingDays(index % 2 == 1 ? 0 : 3);
            return task;
        }).ToArray();
        for (int index = 1; index < tasks.Length; index++)
            project.Dependencies.Add(tasks[index - 1], tasks[index]);

        var schedule = project.CalculateSchedule();
        schedule.Report.ThrowIfErrors();
        var view = project.CreateView(new ProjectViewOptions {
            Kind = ProjectViewKind.Timeline, Timescale = ProjectViewTimescale.Day,
            PageWidth = OfficeLength.Points(1200), PageHeight = OfficeLength.Points(675),
            Columns = new[] { ProjectViewColumn.Name }
        }, schedule);
        project.ApplySchedule(schedule);
        project.Save(Path.Combine(folder, "example.xml"));

        string fonts = Path.Combine(AppContext.BaseDirectory, "Assets", "Fonts");
        var faces = new OfficeFontFaceCollection()
            .Add("Arial", File.ReadAllBytes(Path.Combine(fonts, "Carlito-Regular.ttf")))
            .Add("Arial", File.ReadAllBytes(Path.Combine(fonts, "Carlito-Bold.ttf")), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
        var typography = new OfficeRenderingProfile("timeline-report", faces, OfficeManagedTextShapingProvider.Instance);
        var images = new ProjectImageExportOptions().RenderingProfile(typography).Quality(OfficeImageExportQuality.Print);
        File.WriteAllBytes(Path.Combine(folder, "preview.png"), view.ToImages(options: images).Single().Bytes);
        File.WriteAllBytes(Path.Combine(folder, "preview.svg"), view.ToImages(options: new ProjectImageExportOptions { Format = OfficeImageExportFormat.Svg }.RenderingProfile(typography)).Single().Bytes);
        view.SaveAsPdf(Path.Combine(folder, "preview.pdf"), new ProjectPdfExportOptions { Typography = typography });
        view.SaveAsPowerPoint(Path.Combine(folder, "report.pptx"), new ProjectPowerPointExportOptions { Images = images });
        view.SaveAsExcel(Path.Combine(folder, "report.xlsx"));
    }
}
