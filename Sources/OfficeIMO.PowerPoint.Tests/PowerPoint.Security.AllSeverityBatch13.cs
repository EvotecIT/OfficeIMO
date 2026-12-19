using OfficeIMO.Drawing;
using OfficeIMO.Data;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointAllSeverityBatch13SecurityTests {
    [Fact]
    public void AddTableStopsUnboundedSourceEnumerationAtConfiguredLimit() {
        using PowerPointDocument presentation = PowerPointDocument
            .Create();
        PowerPointSlide slide = presentation.AddSlide();

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(
            () => slide.AddTable(InfiniteRows(),
                options => options.MaxRows = 3));

        Assert.Contains("3-row", exception.Message,
            StringComparison.Ordinal);
    }

    [Fact]
    public void AddTableStopsUnboundedNestedExpansionAtConfiguredLimit() {
        using PowerPointDocument presentation = PowerPointDocument
            .Create();
        PowerPointSlide slide = presentation.AddSlide();
        var rows = new[] {
            new NestedRow { Name = "item", Values = InfiniteValues() }
        };

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(
            () => slide.AddTable(rows, options => {
                options.MaxRows = 3;
                options.CollectionMode = CollectionMode.ExpandRows;
            }));

        Assert.Contains("nested expansion", exception.Message,
            StringComparison.Ordinal);
    }

    [Fact]
    public void AddTableHonorsPerCollectionLimitDuringNestedExpansion() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        var rows = new[] { new NestedRow { Name = "item", Values = InfiniteValues() } };

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            slide.AddTable(rows, options => {
                options.MaxRows = 100;
                options.MaxCollectionItems = 2;
                options.CollectionMode = CollectionMode.ExpandRows;
            }));

        Assert.Contains("2-item", exception.Message, StringComparison.Ordinal);
    }

    private static IEnumerable<SimpleRow> InfiniteRows() {
        int value = 0;
        while (true) yield return new SimpleRow { Value = value++ };
    }

    private static IEnumerable<int> InfiniteValues() {
        int value = 0;
        while (true) yield return value++;
    }

    private sealed class SimpleRow {
        public int Value { get; set; }
    }

    private sealed class NestedRow {
        public string Name { get; set; } = string.Empty;
        public IEnumerable<int> Values { get; set; } = Array.Empty<int>();
    }
}
