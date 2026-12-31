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
            _directoryWithFiles = TestSupport.TestRunFolder.CreateDirectory();
        }

        internal static void AssertRoundTripNumericText(double expected, string? actual) {
            Assert.NotNull(actual);
            Assert.Equal(expected, double.Parse(actual!, NumberStyles.Float, CultureInfo.InvariantCulture));
        }
    }
}
