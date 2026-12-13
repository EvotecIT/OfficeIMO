using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeRateTests {
    [Theory]
    [InlineData("Rates")]
    [InlineData("Rates12")]
    public void NativeRateTablesMatchDesktopExportIncludingEffectiveDatesAndUseCharges(string name) {
        var path = ProjectNativeTests.Fixture(name + ".mpp", "Project2024Rates");
        using var native = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "Project2024Rates"));
        var actual = native.Resources.GetByUid(1).Rates;
        var expected = xml.Resources.GetByUid(1).Rates;
        Assert.Equal(15, actual.Count);
        static object Row(ProjectResourceRate r) => (r.Table, r.From, r.To, r.StandardRate, r.OvertimeRate,
            r.CostPerUse, r.StandardRateFormat, r.OvertimeRateFormat);
        Assert.Equal(expected.Select(Row), actual.Select(Row));
        Assert.Equal(xml.Assignments.Select(a => a.CostRateTable), native.Assignments.Select(a => a.CostRateTable));
        Assert.Equal(new decimal?[] { 8215, 6800, 7400, 8000, 8600 }, native.Assignments.Select(a => a.Cost));
        using var saved = new MemoryStream();
        native.Save(saved);
        Assert.Equal(File.ReadAllBytes(path), saved.ToArray());
    }

    [Theory]
    [InlineData("Rates", "mpp", ProjectFileFormat.Mpp14)]
    [InlineData("Rates", "xml", ProjectFileFormat.Mpp14)]
    [InlineData("Rates12", "mpp", ProjectFileFormat.Mpp12)]
    [InlineData("Rates12", "xml", ProjectFileFormat.Mpp12)]
    public void RateAndTableChangesRetainStoredCostsUntilExplicitCalculation(string name, string extension, ProjectFileFormat format) {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture(name + "." + extension, "Project2024Rates"));
        project.Resources.GetByUid(1).Rates[4].StandardRate = 450;
        project.Assignments[4].CostRateTable = ProjectCostRateTable.C;
        if (extension == "xml") {
            using var expected = ProjectDocument.Load(ProjectNativeTests.Fixture("Recalculated.xml", "Project2024Rates"));
            var result = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
            Assert.False(result.Report.HasErrors);
            Assert.Equal(expected.Assignments.Select(a => a.Cost), result.Assignments.Select(a => a.Cost));
            Assert.Equal(8600m, project.Assignments[4].Cost);
        }
        var report = project.AssessSave(new ProjectSaveOptions { Format = format });
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_WORK_COST_STALE");
        if (extension == "mpp") {
            Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_STORED_TOTALS");
            Assert.ThrowsAny<InvalidOperationException>(() => project.Save(new MemoryStream()));
        }
        using var saved = new MemoryStream();
        project.Save(saved, new ProjectSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
        if (extension == "mpp") {
            var original = File.ReadAllBytes(ProjectNativeTests.Fixture(name + ".mpp", "Project2024Rates"));
            Assert.True(OfficeCompoundFileReader.TryRead(original, out OfficeCompoundFile? before, out _));
            Assert.True(OfficeCompoundFileReader.TryRead(saved.ToArray(), out OfficeCompoundFile? after, out _));
            string root = format == ProjectFileFormat.Mpp12 ? "   112/TBkndRsc/" : "   114/TBkndRsc/";
            Assert.Equal(before!.Streams[root + "VarMeta"], after!.Streams[root + "VarMeta"]);
            byte[] data = before.Streams[root + "Var2Data"];
            int offset = Enumerable.Range(0, data.Length - 7).Single(i => BitConverter.ToDouble(data, i) == 250d);
            BitConverter.GetBytes(450d).CopyTo(data, offset);
            Assert.Equal(data, after.Streams[root + "Var2Data"]);
        }
        saved.Position = 0;
        using var edited = ProjectDocument.Load(saved);
        var rates = edited.Resources.GetByUid(1).Rates;
        Assert.Equal(15, rates.Count);
        Assert.Equal(450m, rates[4].StandardRate);
        Assert.Equal(60m, rates[4].CostPerUse);
        Assert.Equal(ProjectCostRateTable.C, edited.Assignments[4].CostRateTable);
        Assert.Equal(8600m, edited.Assignments[4].Cost);
        rates[4].StandardRateFormat = ProjectRateUnit.Day;
        Assert.Contains(edited.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED" &&
            d.Location == "/Resource[UID=1]/Rate[4]/StandardRateFormat");
    }

    [Theory]
    [InlineData("Rates")]
    [InlineData("Rates12")]
    public void ResizeDatedTablesWithoutChangingOtherRatesOrRecalculatingStoredCosts(string name) {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".mpp", "Project2024Rates"));
        var rates = project.Resources.GetByUid(1).Rates;
        var last = rates[14];
        var next = rates.Add();
        next.Table = ProjectCostRateTable.E;
        next.From = new DateTime(2026, 10, 12);
        next.To = last.To;
        last.To = next.From;
        next.StandardRate = 555;
        next.OvertimeRate = 688;
        next.CostPerUse = 88;
        next.StandardRateFormat = next.OvertimeRateFormat = ProjectRateUnit.Hour;
        var boundary = rates[10].To;
        rates.Remove(rates[10]);
        Assert.Contains(project.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
        rates[9].To = boundary;
        Assert.Contains(project.AssessSave().Diagnostics, d => d.Code == "PROJECT_WORK_COST_STALE");
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        var saved = copy.Resources.GetByUid(1).Rates;
        Assert.Equal(new[] { 3, 3, 3, 2, 4 }, saved.GroupBy(r => r.Table).Select(g => g.Count()));
        Assert.Equal(rates.Select(r => (r.Table, r.From, r.To, r.StandardRate, r.OvertimeRate, r.CostPerUse)),
            saved.Select(r => (r.Table, r.From, r.To, r.StandardRate, r.OvertimeRate, r.CostPerUse)));
        Assert.Equal(project.Assignments.Select(a => a.Cost), copy.Assignments.Select(a => a.Cost));
    }
    [Fact]
    public void OpaqueRatesCannotBeOverwrittenWhenDiagnosticsAreTruncated() {
        static void SetRates(ProjectResource resource) {
            var boundary = new DateTime(2026, 10, 7);
            foreach (int i in new[] { 0, 1 }) {
                var rate = resource.Rates.Add();
                rate.Table = ProjectCostRateTable.A;
                rate.StandardRate = 125 + 50 * i;
                rate.OvertimeRate = 150;
                rate.CostPerUse = 0;
                rate.StandardRateFormat = rate.OvertimeRateFormat = ProjectRateUnit.Hour;
                rate.From = i == 0 ? new DateTime(1984, 1, 1) : boundary;
                rate.To = i == 0 ? boundary : new DateTime(2149, 12, 31, 23, 59, 6);
            }
        }
        using var source = ProjectNativeAuthoringTests.Create();
        var second = source.Resources.AddWork("Reviewer");
        second.DisplayId = 2;
        second.IsNull = false;
        SetRates(source.Resources.GetByUid(1));
        SetRates(second);
        using var output = new MemoryStream();
        source.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        Assert.True(OfficeCompoundFileReader.TryRead(output.ToArray(), out OfficeCompoundFile? file, out _));
        const string path = "   114/TBkndRsc/Var2Data";
        var data = file!.Streams[path];
        var positions = Enumerable.Range(0, data.Length - 7).Where(i => BitConverter.ToDouble(data, i) == 125d).ToArray();
        Assert.Equal(2, positions.Length);
        foreach (int offset in positions) data[offset + 8] = 4;
        var changed = OfficeCompoundFileWriter.Rewrite(file, new Dictionary<string, byte[]> { [path] = data });
        using var plan = ProjectDocument.Load(new MemoryStream(changed), new ProjectLoadOptions { MaxDiagnostics = 1 });
        Assert.Contains(plan.ReadDiagnostics, d => d.Code == "PROJECT_DIAGNOSTICS_TRUNCATED");
        var target = plan.Resources.GetByUid(second.Uid);
        Assert.Empty(target.Rates);
        SetRates(target);
        using var destination = new MemoryStream();
        Assert.Throws<InvalidDataException>(() => plan.Save(destination, new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(0, destination.Length);
    }
}
