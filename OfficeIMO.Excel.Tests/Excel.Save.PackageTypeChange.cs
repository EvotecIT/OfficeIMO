using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void SetVbaProjectInvalidatesThePreviousHandleAcrossAFileSave() {
            string path = Path.Combine(_directoryWithFiles, "SetVbaProject.Replacement.xlsm");
            using var document = ExcelDocument.Create();
            document.AddSheet("Data");
            var original = OfficeVbaProject.Create();
            original.AddModule("Original", "' Original project\r\n");
            ExcelMacroProject stale = document.AddMacro(original.Write().GetBytes());
            var replacement = OfficeVbaProject.Create();
            replacement.AddModule("Replacement", "' Replacement project\r\n");

            document.SetVbaProject(replacement);
            document.Save(path, new ExcelSaveOptions { DisableFastPackageWriter = true });

            Assert.Throws<InvalidOperationException>(stale.Remove);
            using var reopened = ExcelDocument.Load(path);
            Assert.Equal("Replacement", Assert.Single(reopened.ReadVbaProject()!.Modules).Name);
        }

        [Theory]
        [InlineData(".xltx", false, false)]
        [InlineData(".xlsm", false, false)]
        [InlineData(".xltx", true, false)]
        [InlineData(".xlsm", true, false)]
        [InlineData(".xltx", false, true)]
        [InlineData(".xlsm", false, true)]
        [InlineData(".xltx", true, true)]
        [InlineData(".xlsm", true, true)]
        public void Save_as_another_package_type_preserves_retained_worksheet_edits(string extension, bool standardWriter, bool previouslySaved) {
            string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-TypeChange-" + Guid.NewGuid().ToString("N") + extension);
            try {
                using var document = ExcelDocument.Create();
                document.SheetCachingEnabled = false;
                ExcelSheet sheet = document.AddSheet("Report");
                ExcelSheet alias = document.Sheets[0];
                sheet.Cell(1, 1).SetValue("Before format change");
                var options = new ExcelSaveOptions { DisableFastPackageWriter = standardWriter };
                if (previouslySaved) {
                    using var initial = new MemoryStream();
                    document.Save(initial, options);
                }
                document.Save(path, options);
                sheet.Cell(2, 1).SetValue("After format change");
                alias.Cell(2, 1).SetWrapText();
                document.Save(path, options);

                using var saved = ExcelDocument.Load(path);
                Assert.Equal("Before format change", saved["Report"].Cell(1, 1).GetValue<string>());
                Assert.Equal("After format change", saved["Report"].Cell(2, 1).GetValue<string>());
                Assert.True(saved["Report"].Cell(2, 1).GetStyle().WrapText);
                Assert.Empty(sheet.GetTables());
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Promoting_to_a_macro_workbook_preserves_retained_worksheet_edits(bool nativeProject) {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Report");
            document.AddSheet("Keep");
            sheet.Cell(1, 1).SetValue("Before promotion");
            var project = OfficeVbaProject.Create();
            project.AddModule("Helpers", "' Inert worksheet lifetime fixture\r\n");
            if (nativeProject) document.SetVbaProject(project);
            else document.AddMacro(project.Write().GetBytes());
            Assert.Empty(sheet.GetTables());
            sheet.Cell(2, 1).SetValue("After promotion");
            sheet.Cell(2, 1).SetWrapText();
            sheet.SetHidden(true);
            document.Save(stream);

            using var saved = ExcelDocument.Load(stream);
            Assert.True(saved.HasMacros);
            Assert.Equal("Before promotion", saved["Report"].Cell(1, 1).GetValue<string>());
            Assert.Equal("After promotion", saved["Report"].Cell(2, 1).GetValue<string>());
            Assert.True(saved["Report"].Cell(2, 1).GetStyle().WrapText);
            Assert.True(saved["Report"].Hidden);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task Async_and_encrypted_template_saves_preserve_retained_worksheet_edits(bool encrypted) {
            string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-TypeChange-" + Guid.NewGuid().ToString("N") + ".xltx");
            try {
                using var document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).SetValue("Before conversion");
                if (encrypted) document.SaveEncrypted(path, "inert-test-password");
                else await document.SaveAsync(path);
                sheet.Cell(2, 1).SetValue("After conversion");
                sheet.Cell(2, 1).SetWrapText();
                if (encrypted) document.SaveEncrypted(path, "inert-test-password");
                else await document.SaveAsync(path);

                using var saved = encrypted ? ExcelDocument.LoadEncrypted(path, "inert-test-password") : ExcelDocument.Load(path);
                Assert.Equal("Before conversion", saved["Report"].Cell(1, 1).GetValue<string>());
                Assert.Equal("After conversion", saved["Report"].Cell(2, 1).GetValue<string>());
                Assert.True(saved["Report"].Cell(2, 1).GetStyle().WrapText);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
