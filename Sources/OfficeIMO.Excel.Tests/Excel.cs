using System.Globalization;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Provides test setup for Excel documents.
    /// </summary>
    public partial class Excel {
        private readonly string _directoryDocuments;
        private readonly string _directoryWithFiles;
        private readonly string _directoryWithImages;

        public Excel() {
            _directoryDocuments = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents");
            _directoryWithImages = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images");
            // Create a unique per-test directory to avoid parallel write collisions between Excel tests.
            string unique = Guid.NewGuid().ToString("N");
            _directoryWithFiles = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TempDocuments1", unique);
            Directory.CreateDirectory(_directoryWithFiles);
        }

        internal static void AssertRoundTripNumericText(double expected, string? actual) {
            Assert.NotNull(actual);
            Assert.Equal(expected, double.Parse(actual!, NumberStyles.Float, CultureInfo.InvariantCulture));
        }
    }
}
