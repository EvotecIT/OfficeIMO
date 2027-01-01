using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DefinitionRetainsInertContentAndLocatesGapsWhenExecutionIsUnsupported() {
        var before = Field("Code", CrystalSavedFieldType.Int32);
        var contents = DefinitionStream([.. before, .. Record(0x0301, [1, 2, 3]),
            .. Field("Amount", CrystalSavedFieldType.Currency)]);
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", contents),
            new OfficeCompoundStream("QESession", [1, 2, 3])
        ]));
        Assert.Throws<NotSupportedException>(() => CrystalReport.Load(report));
        report.Position = 0;
        var definition = CrystalReport.ReadDefinition(report, new CrystalReportLoadOptions { UseSavedData = true });

        Assert.False(definition.IsComplete);
        Assert.Equal(new[] { "Code", "Amount" }, definition.Fields.Select(field => field.Name));
        Assert.Equal("Currency", definition.Fields[1].DataType);
        Assert.False(definition.Fields is IList<CrystalField>);
        Assert.Contains(definition.Findings, issue => issue.Code == "CRYSTAL_DEFINITION_PARTIAL"
            && issue.Location == "Contents@" + before.Length);
        Assert.Contains(definition.Findings, issue => issue.Location == "QESession" && issue.Code == "CRYSTAL_QESESSION_UNSUPPORTED");
        Assert.Contains(definition.Findings, issue => issue.Code == "CRYSTAL_SAVED_DATA_MISSING");
        Assert.Null(definition.CopySavedRecords());
        Assert.True(report.CanRead);
    }

    [Fact]
    public void DefinitionKeepsChartScopesAndLinkedSelectionsSeparateFromTheParent() {
        using var monthly = MonthlyReport();
        var report = CrystalReport.ReadDefinition(monthly);
        var chart = Assert.Single(report.UnplacedObjects);
        Assert.Equal("Chart", chart.Kind);
        Assert.Equal("Month", Assert.Single(chart.Groups).Interval);
        Assert.Equal("Accounts.Units", Assert.Single(chart.Measures).Field);
        Assert.Equal("Month", Assert.Single(report.Groups).Interval);
        Assert.Equal("Sum", Assert.Single(report.Summaries).Operation);
        Assert.True(Assert.Single(report.Parameters).IsOptional);

        using var linked = SharedNumberReport();
        var root = CrystalReport.ReadDefinition(linked);
        var child = Assert.Single(root.Subreports);
        Assert.Equal("ParentId", Assert.Single(child.Links).Parameter);
        Assert.NotNull(child.Definition);
        Assert.Contains(child.Definition.Fields, field => field.Name == "Amount");
        Assert.DoesNotContain(root.Fields, field => field.Name == "Amount");
        Assert.Contains(root.Formulas, formula => formula.Purpose == "RecordSelection" && formula.Expression == "{Items.Id} <= 10");
        Assert.Contains(root.Sections, section => section.Objects.Any(item => item.Kind == "Subreport" && item.Name == child.ObjectName));
    }

    [Fact]
    public async Task DefinitionUsesOneBoundedAsyncReadAndLeavesOwnershipWithTheCaller() {
        byte[] bytes = OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(Field("Amount", CrystalSavedFieldType.Currency)))
        ]);
        using var source = new AsyncDefinitionInput(bytes);
        var options = new CrystalReportLoadOptions { MaxInputBytes = bytes.Length };
        var definition = await CrystalReport.ReadDefinitionAsync(source, options);
        Assert.True(definition.IsComplete);
        Assert.Equal("Amount", Assert.Single(definition.Fields).Name);
        Assert.Equal(bytes.Length, source.BytesRead);
        Assert.True(source.CanRead);

        options.MaxInputBytes = 32;
        using var other = new AsyncDefinitionInput(bytes);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            CrystalReport.ReadDefinitionAsync(other, options, new CancellationToken(canceled: true)));
        Assert.Equal(0, other.BytesRead);
        await Assert.ThrowsAsync<OfficeLimitExceededException>(() => CrystalReport.ReadDefinitionAsync(other, options));
        Assert.Equal(33, other.BytesRead);
        Assert.True(other.CanRead);
    }

    private sealed class AsyncDefinitionInput(byte[] data) : Stream {
        private bool _disposed;
        private bool _ended;
        internal int BytesRead { get; private set; }

        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (_ended || _disposed) throw new InvalidOperationException();
            int size = Math.Min(Math.Min(127, count), data.Length - BytesRead);
            Buffer.BlockCopy(data, BytesRead, buffer, offset, size);
            BytesRead += size;
            _ended = size == 0;
            return Task.FromResult(size);
        }

        public override bool CanRead => !_disposed;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => throw new NotSupportedException();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            _disposed = true;
            base.Dispose(disposing);
        }
    }
}
