using Xunit;

namespace OfficeIMO.Tests;

public sealed class CoreTextSearchTests {
    [Fact]
    public void RegularExpressionModeReplacesGroupsAndKeepsCaseAndWordSettings() {
        var options = new OfficeTextSearchOptions { MatchMode = OfficeTextMatchMode.RegularExpression };
        int count = 0;
        string replaced = OfficeTextSearch.Replace("Order 12 items, order 7 ITEMS, 3items", @"(\d+) items", "$1 pieces", options, ref count);
        Assert.Equal("Order 12 pieces, order 7 pieces, 3items", replaced);
        Assert.Equal(2, count);

        options.MatchCase = true;
        Assert.Equal(1, OfficeTextSearch.Count("Order 12 items, order 7 ITEMS", @"\d+ items", options));

        options.MatchCase = false;
        options.WholeWords = true;
        Assert.Equal(1, OfficeTextSearch.Count("cat category cat_x cat", "cat", options, followingText: "s"));

        Assert.Equal(1, OfficeTextSearch.Count("a.b axb", "a.b", new OfficeTextSearchOptions()));
        Assert.Equal(2, OfficeTextSearch.Count("a.b axb", "a.b", new OfficeTextSearchOptions { MatchMode = OfficeTextMatchMode.RegularExpression }));
        Assert.Throws<ArgumentException>(() => OfficeTextSearch.Count("text", "(", options));
    }
}
