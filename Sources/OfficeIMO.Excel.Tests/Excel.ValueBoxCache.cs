using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelValueBoxCacheTests {
    [Fact]
    public void Shared_boxes_read_exactly_as_the_value_they_replace() {
        var cache = new ExcelValueBoxCache();
        try {
            Assert.Same(cache.Box(42d), cache.Box(42d));
            // Equal under == but not the same value: each keeps its own box.
            Assert.Equal(BitConverter.DoubleToInt64Bits(0d), BitConverter.DoubleToInt64Bits((double)cache.Box(0d)));
            Assert.Equal(BitConverter.DoubleToInt64Bits(-0d), BitConverter.DoubleToInt64Bits((double)cache.Box(-0d)));

            var day = new DateTime(2024, 2, 29, 0, 0, 0, DateTimeKind.Unspecified);
            Assert.Same(cache.Box(day), cache.Box(day));
            Assert.Equal(DateTimeKind.Utc, ((DateTime)cache.Box(DateTime.SpecifyKind(day, DateTimeKind.Utc))).Kind);
            Assert.Equal(DateTimeKind.Unspecified, ((DateTime)cache.Box(day)).Kind);
        } finally {
            cache.Release();
        }
    }
}
