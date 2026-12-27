#if NETFRAMEWORK
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Save_to_target_without_delete_sharing_preserves_target_and_retained_edits() {
            string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-LockedSave-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try {
                string targetPath = Path.Combine(directory, "target.xlsx");
                using (var existing = ExcelDocument.Create()) {
                    existing.AddSheet("Original target").Cell(1, 1).SetValue("Target before failure");
                    existing.Save(targetPath);
                }
                byte[] originalTarget = File.ReadAllBytes(targetPath);

                using var document = ExcelDocument.Create();
                ExcelSheet retainedSheet = document.AddSheet("Report");
                retainedSheet.Cell(1, 1).SetValue("Live before failure");
                var retainedProperty = new OfficeCustomProperty("Property before failure");
                document.CustomProperties.Set("Review", retainedProperty);

                // Windows permits ordinary access but rejects replacing or moving this open target.
                using (var targetHandle = new FileStream(targetPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)) {
                    Assert.Equal(targetPath, Assert.Throws<OfficeFileInUseException>(() => document.Save(targetPath)).Path);
                    Assert.Equal(originalTarget, File.ReadAllBytes(targetPath));
                }

                retainedSheet.Cell(1, 1).SetValue("Live after failure");
                Assert.Same(retainedProperty, document.CustomProperties["Review"]);
                document.CustomProperties.Set("Review", new OfficeCustomProperty("Property after failure"));
                document.Save(targetPath);

                using var reopened = ExcelDocument.Load(targetPath);
                Assert.Equal("Live after failure", reopened["Report"].Cell(1, 1).GetValue<string>());
                Assert.Equal("Property after failure", reopened.CustomProperties["Review"].Value);
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }
    }
}
#endif
