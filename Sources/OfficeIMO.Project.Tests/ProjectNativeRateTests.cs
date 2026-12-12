using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project.Tests;

public sealed class ProjectNativeRateTests {
    [Fact]
    public void NativeRateTablesMatchDesktopExportIncludingEffectiveDatesAndUseCharges() {
        var path = ProjectNativeTests.Fixture("Rates.mpp", "Project2024Rates");
        using var native = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture("Rates.xml", "Project2024Rates"));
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
    [InlineData("mpp")]
    [InlineData("xml")]
    public void RateAndTableChangesRetainStoredCostsUntilExplicitCalculation(string extension) {
        using var project = ProjectDocument.Load(ProjectNativeTests.Fixture("Rates." + extension, "Project2024Rates"));
        project.Resources.GetByUid(1).Rates[4].StandardRate = 450;
        project.Assignments[4].CostRateTable = ProjectCostRateTable.C;
        if (extension == "xml") {
            using var expected = ProjectDocument.Load(ProjectNativeTests.Fixture("Recalculated.xml", "Project2024Rates"));
            var result = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
            Assert.False(result.Report.HasErrors);
            Assert.Equal(expected.Assignments.Select(a => a.Cost), result.Assignments.Select(a => a.Cost));
            Assert.Equal(8600m, project.Assignments[4].Cost);
        }
        var report = project.AssessSave("rates.mpp");
        Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_WORK_COST_STALE");
        if (extension == "mpp") {
            Assert.Contains(report.Diagnostics, d => d.Code == "PROJECT_NATIVE_STORED_TOTALS");
            Assert.ThrowsAny<InvalidOperationException>(() => project.Save(new MemoryStream()));
        }
        using var saved = new MemoryStream();
        project.Save(saved, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14, AllowLoss = true });
        if (extension == "mpp") {
            var original = File.ReadAllBytes(ProjectNativeTests.Fixture("Rates.mpp", "Project2024Rates"));
            Assert.True(OfficeCompoundFileReader.TryRead(original, out OfficeCompoundFile? before, out _));
            Assert.True(OfficeCompoundFileReader.TryRead(saved.ToArray(), out OfficeCompoundFile? after, out _));
            const string root = "   114/TBkndRsc/";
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
        rates[4].StandardRateFormat = 3;
        Assert.Contains(edited.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED" &&
            d.Location == "/Resource[UID=1]/Rate[4]/StandardRateFormat");
    }
}
