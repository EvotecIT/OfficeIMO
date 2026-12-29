using System.Globalization;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public sealed partial class SharedStringIndexTests {
    [Theory]
    [InlineData("", 128 * 1024)]
    [InlineData("x:", 1000 * 1024 + 7)]
    public void OverlappedTable_ReadsTheSameValuesAsOneScan(string prefix, int step) {
        (string items, List<string> expected) = CreateLargeTable(prefix);
        using SharedStringCache cache = BuildWhileInflating(items, prefix, step, new ExcelReaderOptions());

        Assert.Equal(expected.Count, cache.Count);
        for (int index = 0; index < expected.Count; index++) {
            Assert.Equal(expected[index], cache.Get(index));
            Assert.True(cache.TryGetUtf8(index, out ArraySegment<byte> text));
            Assert.Equal(expected[index], Decode(text));
        }
    }

    [Theory]
    [InlineData(0.1)]
    [InlineData(0.5)]
    [InlineData(0.99)]
    public void OverlappedTable_ReportsDamageInAnyRange(double place) {
        string items = CreateLargeTable("").Items;
        int item = items.IndexOf("<si><t>Customer", (int)(items.Length * place), StringComparison.Ordinal);
        string damaged = items.Insert(item + "<si><t>".Length, "&unknown;");

        using SharedStringCache cache = BuildWhileInflating(damaged, "", 128 * 1024, new ExcelReaderOptions());
        Assert.Throws<XlsxTabularFastPathNotSupportedException>(() => cache.Get(0));
    }

    [Fact]
    public void OverlappedTable_AppliesLimitsAcrossRanges() {
        (string items, List<string> expected) = CreateLargeTable("");
        using SharedStringCache allowed = BuildWhileInflating(items, "", 128 * 1024,
            new ExcelReaderOptions { MaxSharedStringItems = expected.Count });
        Assert.Equal(expected.Count, allowed.Count);

        using SharedStringCache tooMany = BuildWhileInflating(items, "", 128 * 1024,
            new ExcelReaderOptions { MaxSharedStringItems = expected.Count - 1 });
        Assert.Throws<OfficeLimitExceededException>(() => tooMany.Get(0));
        using SharedStringCache tooLong = BuildWhileInflating(items, "", 128 * 1024,
            new ExcelReaderOptions { MaxSharedStringCharacters = expected.Sum(static text => (long)text.Length) - 1 });
        Assert.Throws<OfficeLimitExceededException>(() => tooLong.Get(0));
    }

    [Fact]
    public void OverlappedTable_ReadsAnItemLongerThanARange() {
        string text = new string('x', 1200 * 1024);
        string items = "<si><t>first</t></si><si><t>" + text + "</t></si>" + CreateLargeTable("").Items;
        using SharedStringCache cache = BuildWhileInflating(items, "", 1001, new ExcelReaderOptions { MaxSharedStringItemCharacters = text.Length });
        Assert.Equal("first", cache.Get(0));
        Assert.Equal(text, cache.Get(1));
        Assert.Equal("run0", cache.Get(2));
        Assert.Equal(50002, cache.Count);
    }

    [Theory]
    [InlineData(null, 3)]
    [InlineData(8, 3)]
    [InlineData(3, 2)]
    [InlineData(2, 1)]
    [InlineData(1, 0)]
    public void OverlappedTable_CountsTheReaderTowardsTheParallelLimit(int? maximumDegree, int expected) {
        var execution = new ExcelExecutionPolicy { MaxDegreeOfParallelism = maximumDegree };
        // .NET Framework reads on the calling thread only.
        Assert.Equal(ExcelExecutionPolicy.SupportsBackgroundProcessing ? expected : 0, SharedStringCache.GetScanHelperLimit(execution));
    }

    // About two megabytes, with text that has to be decoded or joined in every range.
    private static (string Items, List<string> Expected) CreateLargeTable(string prefix) {
        var items = new StringBuilder();
        var expected = new List<string>();
        for (int index = 0; index < 50000; index++) {
            string number = index.ToString(CultureInfo.InvariantCulture);
            if (index % 97 == 0) {
                items.Append($"<{prefix}si><{prefix}r><{prefix}t>run</{prefix}t></{prefix}r><{prefix}r><{prefix}t>{number}</{prefix}t></{prefix}r></{prefix}si>");
                expected.Add("run" + number);
            } else if (index % 89 == 0) {
                items.Append($"<{prefix}si><{prefix}t>A &amp; {number}</{prefix}t></{prefix}si>");
                expected.Add("A & " + number);
            } else {
                items.Append($"<{prefix}si><{prefix}t>Customer é {number}</{prefix}t></{prefix}si>");
                expected.Add("Customer é " + number);
            }
        }
        return (items.ToString(), expected);
    }

    private static SharedStringCache BuildWhileInflating(string items, string prefix, int step, ExcelReaderOptions options) =>
        SharedStringCache.Build(progress => {
            OpenXmlPooledPartStream stream = CreateStream(items, prefix: prefix);
            byte[] buffer = stream.BorrowBuffer(out int length);
            for (int written = Math.Min(step, length); ; written = Math.Min(written + step, length)) {
                progress?.Written(buffer, written, length);
                if (written == length) return stream;
            }
        }, options);
}
