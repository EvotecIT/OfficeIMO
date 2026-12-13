namespace OfficeIMO.Project.Tests;

public sealed class ProjectCostAssignmentBoundaryTests {
    private static readonly DateTime Monday = new(2026, 10, 5, 8, 0, 0);

    [Fact]
    public void LaborChangesKeepTheMaterialCurveAndBoundTheTaskFinish() {
        using var project = ProjectDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Project2024Materials", "Labor.xml"));
        var options = new ProjectScheduleOptions { CalculateAssignments = true };
        for (int pass = 0; pass < 2; pass++) {
            var result = project.CalculateSchedule(options);
            result.Report.ThrowIfErrors();
            var parts = result.Assignments.Where(a => a.MaterialQuantity.HasValue).ToArray();
            Assert.Equal(new decimal?[] { 3, 6, 3, 6 }, parts.Select(a => a.MaterialQuantity));
            Assert.All(parts, p => Assert.Equal(Monday.AddDays(1).AddHours(9), p.Finish));
            foreach (var row in result.Tasks.Where(t => !t.IsSummary)) {
                Assert.Equal(row.TaskUid <= 2 ? Monday.AddDays(1).AddHours(9) : Monday.AddDays(2).AddHours(9), row.Finish);
                Assert.Equal(row.TaskUid <= 2 ? 480m : 1440m, row.Calculation!.Work.Minutes);
            }
            project.ApplySchedule(result);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void StoredConsumptionIsNeverRescaledImplicitly(bool variable) {
        using var project = ProjectDocument.Create();
        project.Settings.StartDate = Monday;
        project.Calendar = project.Calendars.AddStandardWorkingWeek();
        var task = project.Tasks.Add("Delivery");
        task.Type = ProjectTaskType.FixedUnits;
        task.Duration = ProjectDuration.WorkingDays(2);
        project.Assignments.Add(task, project.Resources.AddWork("Engineer"), ProjectUnits.Percent(100)).Work = ProjectWork.Hours(8);
        var parts = project.Assignments.Add(task, project.Resources.AddMaterial("Parts"), ProjectUnits.Fraction(3));
        parts.HasFixedRateUnits = !variable;
        if (variable) parts.MaterialRateScale = ProjectRateUnit.Day;
        parts.Work = ProjectWork.Hours(variable ? 6 : 3);
        var result = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_CALCULATION_UNSUPPORTED");
        Assert.Throws<InvalidDataException>(() => project.ApplySchedule(result));
        Assert.Null(parts.Start);
        Assert.Equal(variable ? 360m : 180m, parts.Work!.Value.Minutes);
    }

    [Theory]
    [InlineData("Duration.xml")]
    [InlineData("Progress.xml")]
    [InlineData("Backward.xml")]
    [InlineData("Closure.xml")]
    public void ProjectMaterialScaleAndStoredCurvesUseTheSameQuantities(string name) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "Project2024Materials", name);
        using var project = ProjectDocument.Load(path);
        var parts = project.Assignments.Where(a => a.Resource?.Type == ProjectResourceType.Material).ToArray();
        Assert.Equal(4, parts.Length);
        Assert.All(parts, a => Assert.Equal(3m, a.Units!.Value.Value));
        var result = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        result.Report.ThrowIfErrors();
        var calculated = result.Assignments.Where(a => a.MaterialQuantity.HasValue).ToArray();
        Assert.Equal(new decimal?[] { 3, 3, 3, 9 }, calculated.Select(a => a.MaterialQuantity));
        Assert.Equal(new decimal?[] { 30, 30, 30, 90 }, calculated.Select(a => a.Cost));
        foreach (var plan in calculated) {
            var stored = parts.Single(a => a.Uid == plan.AssignmentUid);
            Assert.Equal(stored.Start, plan.Start);
            Assert.Equal(stored.Finish, plan.Finish);
            Assert.Equal(stored.ActualWork!.Value.Minutes, plan.ActualWork.Minutes);
            Assert.Equal(stored.ActualCost, plan.ActualCost);
        }
        parts[1].Units = ProjectUnits.Fraction(6);
        var xml = System.Xml.Linq.XDocument.Parse(project.ToXml());
        var ns = xml.Root!.Name.Namespace;
        var assignment = xml.Descendants(ns + "Assignment").Single(a => (int?)a.Element(ns + "UID") == parts[1].Uid);
        Assert.Equal(0.75m, (decimal)assignment.Element(ns + "Units")!);
    }

    [Theory]
    [InlineData(false, false, 8)]
    [InlineData(true, false, 8)]
    [InlineData(false, true, 8)]
    [InlineData(true, true, 8)]
    [InlineData(false, false, 24)]
    [InlineData(true, false, 24)]
    [InlineData(false, true, 24)]
    [InlineData(true, true, 24)]
    public void UnstartedMaterialFollowsCalculatedLaborDuration(bool variable, bool backward, int workHours) {
        using var document = ProjectDocument.Create(); document.Calendar = document.Calendars.AddStandardWorkingWeek();
        document.Settings.StartDate = Monday;
        if (backward) { document.Settings.ScheduleFromStart = false; document.Settings.FinishDate = Monday.AddDays(3).AddHours(9); }
        var task = document.Tasks.Add("Delivery"); task.Type = ProjectTaskType.FixedUnits; task.Duration = ProjectDuration.WorkingDays(2);
        var engineer = document.Resources.AddWork("Engineer"); engineer.StandardRate = 100m;
        document.Assignments.Add(task, engineer, ProjectUnits.Percent(100)).Work = ProjectWork.Hours(workHours);
        var parts = document.Resources.AddMaterial("Parts"); parts.StandardRate = 10m;
        var material = document.Assignments.Add(task, parts, ProjectUnits.Fraction(3));
        material.HasFixedRateUnits = !variable; if (variable) material.MaterialRateScale = ProjectRateUnit.Day;
        var result = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        result.Report.ThrowIfErrors();
        var plan = result.Assignments.Single(a => a.AssignmentUid == material.Uid);
        decimal quantity = variable ? 3m * workHours / 8m : 3m;
        Assert.Equal(quantity, plan.MaterialQuantity);
        Assert.Equal(quantity * 10m, plan.Cost);
        Assert.Equal(Assert.Single(result.Tasks).Start, plan.Start);
        Assert.Equal(Assert.Single(result.Tasks).Finish, plan.Finish);
        document.ApplySchedule(result);
        var repeated = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        repeated.Report.ThrowIfErrors();
        Assert.Equal(quantity, repeated.Assignments.Single(a => a.AssignmentUid == material.Uid).MaterialQuantity);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void CostAssignmentsFollowTheFinalTaskSpanAndBaseline(bool shortShifts, bool costFirst) {
        using var document = ProjectDocument.Create(); document.Calendar = document.Calendars.AddStandardWorkingWeek();
        document.Settings.StartDate = Monday;
        var task = document.Tasks.Add("Delivery"); task.Type = ProjectTaskType.FixedWork;
        task.Duration = ProjectDuration.WorkingDays(1);
        var labor = document.Resources.AddWork("Engineer"); labor.StandardRate = 100m;
        if (shortShifts) {
            labor.Calendar = document.Calendars.AddStandardWorkingWeek("Short shifts");
            for (int day = 1; day <= 5; day++) labor.Calendar.SetWorkingDay((DayOfWeek)day, ProjectWorkingTime.Hours(8, 12));
        }
        var expense = document.Resources.AddCost("Travel");
        ProjectAssignment cost;
        if (costFirst) { cost = document.Assignments.Add(task, expense); document.Assignments.Add(task, labor).Work = ProjectWork.Hours(16); }
        else { document.Assignments.Add(task, labor).Work = ProjectWork.Hours(16); cost = document.Assignments.Add(task, expense); }
        cost.Cost = 500m; cost.ActualCost = 100m;
        var schedule = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true }); schedule.Report.ThrowIfErrors();
        var taskPlan = Assert.Single(schedule.Tasks); var costPlan = schedule.Assignments.Single(a => a.AssignmentUid == cost.Uid);
        Assert.Equal(Monday.AddDays(shortShifts ? 3 : 1).AddHours(shortShifts ? 4 : 9), taskPlan.Finish);
        Assert.Equal(taskPlan.Start, costPlan.Start); Assert.Equal(taskPlan.Finish, costPlan.Finish);
        var remaining = Assert.Single(costPlan.Costs, c => !c.IsActual);
        Assert.Equal(taskPlan.Finish, remaining.Start); Assert.Equal(taskPlan.Finish, remaining.Finish); Assert.Equal(400m, remaining.Cost);
        Assert.Equal(taskPlan.Start, Assert.Single(costPlan.Costs, c => c.IsActual).Start);
        document.ApplySchedule(schedule);
        Assert.Equal(task.Finish, cost.Finish); Assert.Equal(2100m, task.Cost);
        var current = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true }); current.Report.ThrowIfErrors();
        document.CaptureBaseline(current);
        Assert.Equal(task.Finish, cost.Baselines.Single().Finish);
        using var reopened = document.Clone();
        Assert.Equal(task.Finish, reopened.Assignments.GetByUid(cost.Uid).Finish);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CostAssignmentsUseTheSelectedBackwardOrManualBounds(bool manual) {
        using var document = ProjectDocument.Create(); document.Calendar = document.Calendars.AddStandardWorkingWeek();
        document.Settings.StartDate = Monday;
        var task = document.Tasks.Add("Delivery"); task.Duration = ProjectDuration.WorkingDays(1);
        var labor = document.Resources.AddWork("Engineer"); labor.StandardRate = 100m;
        document.Assignments.Add(task, labor).Work = ProjectWork.Hours(16);
        var cost = document.Assignments.Add(task, document.Resources.AddCost("Travel")); cost.Cost = 500m;
        if (manual) { task.IsManual = true; task.Start = Monday; task.Finish = Monday.AddDays(2).AddHours(9); }
        else { document.Settings.ScheduleFromStart = false; document.Settings.FinishDate = Monday.AddDays(3).AddHours(9); }
        var result = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true }); result.Report.ThrowIfErrors();
        var taskPlan = Assert.Single(result.Tasks); var costPlan = result.Assignments.Single(a => a.AssignmentUid == cost.Uid);
        Assert.Equal(manual ? task.Start : Monday.AddDays(2), taskPlan.Start);
        Assert.Equal(manual ? task.Finish : document.Settings.FinishDate, taskPlan.Finish);
        Assert.Equal(taskPlan.Start, costPlan.Start); Assert.Equal(taskPlan.Finish, costPlan.Finish);
        Assert.Equal(taskPlan.Finish, Assert.Single(costPlan.Costs, c => !c.IsActual).Finish);
    }

    [Fact]
    public void SummaryAssignmentsCannotDisappearFromAnAssignmentCalculation() {
        using var document = ProjectDocument.Create(); document.Calendar = document.Calendars.AddStandardWorkingWeek();
        document.Settings.StartDate = Monday;
        var summary = document.Tasks.AddSummary("Phase"); summary.Children.Add("Delivery").Duration = ProjectDuration.WorkingDays(1);
        document.Assignments.Add(summary, document.Resources.AddCost("Travel")).Cost = 500m;
        var result = document.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
        Assert.Contains(result.Report.Diagnostics, d => d.Code == "PROJECT_SUMMARY_ASSIGNMENT_PROFILE" && d.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Throws<InvalidDataException>(() => document.ApplySchedule(result));
    }
}
