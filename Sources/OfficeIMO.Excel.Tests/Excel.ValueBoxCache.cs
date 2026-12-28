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

    [Fact]
    public void Fractions_keep_their_value_whether_they_repeat_or_not() {
        var cache = new ExcelValueBoxCache();
        try {
            object low = cache.Box(19.99), high = cache.Box(29.99);
            for (int row = 0; row < 1_000; row++) {
                Assert.Same(low, cache.Box(19.99));
                Assert.Same(high, cache.Box(29.99));
            }
            // Far more different fractions than the cache holds.
            for (int index = 0; index < 10_000; index++) {
                double value = index + 0.1 + index / 7e9;
                Assert.Equal(BitConverter.DoubleToInt64Bits(value), BitConverter.DoubleToInt64Bits((double)cache.Box(value)));
            }
            Assert.Equal(19.99, cache.Box(19.99));
            Assert.Equal(double.NaN, cache.Box(double.NaN));
        } finally {
            cache.Release();
        }
    }
}
