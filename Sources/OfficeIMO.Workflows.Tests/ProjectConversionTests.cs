using OfficeIMO.Excel;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows.Tests;

public sealed class ProjectConversionTests {
    private static Task<OfficeWorkflowResult> ConvertSchedule(string source, string destination) {
        var route = OfficeWorkflowCatalog.Find(Path.GetExtension(source), Path.GetExtension(destination), executableOnly: true);
        Assert.NotNull(route);
        return OfficeWorkflow.RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = source,
            OutputPath = destination,
            ConversionRouteId = route.Id
        });
    }

    [Fact]
    public async Task ReopensNativeScheduleAndExportsStoredValuesWithExplicitLossEvidence() {
        var root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")));
        try {
            string source = Path.Combine(root.FullName, "source.xml");
            string native = Path.Combine(root.FullName, "plan.mpp");
            string export = Path.Combine(root.FullName, "export.xml");
            string report = Path.Combine(root.FullName, "report.xlsx");
            using var project = ProjectDocument.Create();
            project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            project.Calendar = project.Calendars.AddStandardWorkingWeek();
            var engineer = project.Resources.AddWork("Engineer");
            var phase = project.Tasks.AddSummary("Delivery");
            var design = phase.Children.Add("Design");
            design.Duration = ProjectDuration.WorkingDays(3);
            var build = phase.Children.Add("Build");
            build.Duration = ProjectDuration.WorkingDays(5);
            project.Dependencies.Add(design, build);
            project.Assignments.Add(build, engineer, ProjectUnits.Percent(50));
            project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
            project.Save(source);

            var created = await ConvertSchedule(source, native);
            Assert.True(created.Succeeded, created.Summary);
            using var loaded = ProjectDocument.Load(native);
            Assert.Equal(ProjectFileFormat.Mpp14, loaded.Inspect().DefaultSaveFormat);
            Assert.Equal(1200m, loaded.Assignments.Single().Work!.Value.Minutes);
            var before = File.ReadAllBytes(native);

            var xml = await ConvertSchedule(native, export);
            Assert.True(xml.Succeeded, xml.Summary);
            Assert.Contains(xml.Diagnostics, d => d.Code == "PROJECT_NATIVE_PRESENTATION_LOSS");
            using var restored = ProjectDocument.Load(export);
            Assert.Equal("Build", restored.Tasks.GetByUid(build.Uid).Name);
            Assert.Equal(phase.Uid, restored.Tasks.GetByUid(build.Uid).Parent!.Uid);

            var excel = await ConvertSchedule(native, report);
            Assert.True(excel.Succeeded, excel.Summary);
            Assert.Contains(excel.Diagnostics, d => d.Code == "PROJECT_TABLE_PROJECTION");
            using var workbook = ExcelDocument.Load(report);
            Assert.Equal(new[] { "Tasks", "Resources", "Assignments", "Calendars", "Transfer notes" },
                workbook.Sheets.Select(sheet => sheet.Name));
            Assert.Empty(workbook.ValidateDocument());
            Assert.Equal(before, File.ReadAllBytes(native));
        } finally { root.Delete(true); }
    }

    [Fact]
    public async Task UnrepresentableInputLeavesTheNativeDestinationIntact() {
        var root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")));
        try {
            string source = Path.Combine(root.FullName, "source.xml");
            string target = Path.Combine(root.FullName, "plan.mpp");
            using var project = ProjectDocument.Create();
            project.Tasks.Add("Missing calendar");
            project.Save(source);
            byte[] previous = [2, 4, 6];
            File.WriteAllBytes(target, previous);
            var result = await OfficeWorkflow.RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = target,
                ConversionRouteId = "project-xml-mpp", FileConflict = OfficeFileConflictPolicy.Replace
            });
            Assert.False(result.Succeeded);
            Assert.Equal(previous, File.ReadAllBytes(target));
            Assert.Empty(Directory.GetFiles(root.FullName, ".*.tmp"));
        } finally { root.Delete(true); }
    }
}
