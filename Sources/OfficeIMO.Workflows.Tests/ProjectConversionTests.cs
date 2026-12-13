using OfficeIMO.Excel;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows.Tests;

public sealed class ProjectConversionTests {
    [Fact]
    public async Task ExportsMpxWithTheSelectedCurrency() {
        var root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")));
        try {
            string source = Path.Combine(root.FullName, "task.mpx");
            string target = Path.Combine(root.FullName, "task.xml");
            File.WriteAllText(source, "MPX,Fixture,4.0,ANSI\r\n61,90,98,1,40\r\n70,1,1,Task,1d\r\n", System.Text.Encoding.ASCII);
            var result = await OfficeWorkflow.RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert, InputPath = source, OutputPath = target,
                ConversionRouteId = "project-xml",
                ConversionOptions = new OfficeConversionOptions {
                    RouteOptions = new OfficeWorkflowRouteOptions { ProjectCurrencyCode = "PLN" }
                }
            });
            Assert.True(result.Succeeded, result.Summary);
            using var xml = ProjectDocument.Load(target);
            Assert.Equal("PLN", xml.Settings.CurrencyCode);
            Assert.Equal("Task", Assert.Single(xml.AllTasks).Name);
        } finally { root.Delete(true); }
    }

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
            foreach (var (route, extension, code) in new[] {
                ("project-xml", ".xml", "PROJECT_NATIVE_PRESENTATION_LOSS"),
                ("project-xlsx", ".xlsx", "PROJECT_TABLE_PROJECTION"),
                ("project-pdf", ".pdf", "PROJECT_STORED_REPORT"),
                ("project-html", ".html", "PROJECT_STORED_REPORT"),
                ("project-docx", ".docx", "PROJECT_STORED_REPORT"),
                ("project-pptx", ".pptx", "PROJECT_STORED_REPORT")
            }) {
                string target = Path.Combine(root.FullName, "strict" + extension);
                File.WriteAllText(target, "original");
                var strict = await OfficeWorkflow.RunAsync(new OfficeWorkflowRequest {
                    Operation = OfficeWorkflowOperation.Convert, InputPath = native, OutputPath = target,
                    ConversionRouteId = route, FileConflict = OfficeFileConflictPolicy.Replace,
                    ConversionOptions = new OfficeConversionOptions { LossPolicy = OfficeLossPolicy.Fail }
                });
                Assert.False(strict.Succeeded);
                Assert.Equal("original", File.ReadAllText(target));
                Assert.Contains(strict.Diagnostics, d => d.Code == code);
            }
            Assert.Equal(before, File.ReadAllBytes(native));
        } finally { root.Delete(true); }
    }

    [Fact]
    public async Task RejectsApplicationTemplateEvenWhenTheProviderUsesAnOpaqueUri() {
        var root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")));
        try {
            string template = Path.Combine(root.FullName, "local.mpt");
            using var project = ProjectDocument.Create();
            project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            project.Calendar = project.Calendars.AddStandardWorkingWeek();
            project.Tasks.Add("Template");
            project.Save(template, new ProjectSaveOptions { Format = ProjectFileFormat.Mpt14, LossPolicy = OfficeLossPolicy.Report });
            var bytes = File.ReadAllBytes(template);
            async Task<OfficeWorkflowResult> ConvertTemplate(string name) =>
                await OfficeWorkflow.RunAsync(new OfficeWorkflowRequest {
                    Operation = OfficeWorkflowOperation.Convert, InputPath = "content://provider/document",
                    InputStream = new(name, _ => Task.FromResult<Stream>(new MemoryStream(bytes, false))),
                    OutputPath = Path.Combine(root.FullName, name + ".xlsx"), ConversionRouteId = "project-xlsx"
                });
            var local = await ConvertTemplate("local.mpt");
            Assert.True(local.Succeeded, local.Summary);
            var global = await ConvertTemplate("Global.mpt");
            Assert.False(global.Succeeded);
            Assert.False(File.Exists(Path.Combine(root.FullName, "Global.mpt.xlsx")));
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
