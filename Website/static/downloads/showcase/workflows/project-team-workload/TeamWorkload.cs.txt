using OfficeIMO.Drawing;
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Finds people who are booked twice on the same day and moves their tasks until nobody is.</summary>
internal static class TeamWorkload {
    internal static void Create(string folder) {
        using var project = ProjectDocument.Create();
        project.Name = "Customer portal / team workload";
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);

        var maya = project.Resources.AddWork("Maya Ellis");
        var leon = project.Resources.AddWork("Leon Brooks");
        var sofia = project.Resources.AddWork("Sofia Chen");
        var design = Book("Design the sign-in page", 3, maya);
        var access = Book("Review access rights", 2, maya);
        var build = Book("Build the order page", 4, leon);
        var fixes = Book("Fix reported defects", 2, leon);
        var guide = Book("Write the user guide", 3, sofia);
        var test = Book("Test the release", 2, sofia);
        project.Dependencies.Add(design, build);
        project.Dependencies.Add(build, test);

        project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
        SaveWorkload("before.png");

        // Leveling keeps the links and delays tasks until each person has one full day of work at most.
        var leveling = project.CalculateLeveling();
        foreach (var move in leveling.Moves)
            Console.WriteLine($"Task {move.TaskUid}: {move.OriginalStart:d} to {move.NotBefore:d}");
        project.ApplyLeveling(leveling);
        project.Save(Path.Combine(folder, "example.xml"));
        SaveWorkload("preview.png").SaveAsPdf(Path.Combine(folder, "preview.pdf"));

        ProjectTask Book(string name, decimal days, ProjectResource person) {
            var task = project.Tasks.Add(name);
            task.Duration = ProjectDuration.WorkingDays(days);
            project.Assignments.Add(task, person);
            return task;
        }

        ProjectView SaveWorkload(string picture) {
            var schedule = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
            var view = project.CreateView(new ProjectViewOptions {
                Kind = ProjectViewKind.ResourceHistogram, Timescale = ProjectViewTimescale.Day,
                PageWidth = OfficeLength.Points(1200), PageHeight = OfficeLength.Points(675),
                Columns = new[] { ProjectViewColumn.Name }
            }, schedule);
            File.WriteAllBytes(Path.Combine(folder, picture), view.ToImages().Single().Bytes);
            return view;
        }
    }
}
