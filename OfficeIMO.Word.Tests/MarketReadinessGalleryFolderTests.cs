using OfficeIMO.Examples.Word;
using Xunit;

namespace OfficeIMO.Tests {
    // The Word market readiness example writes into a folder people may keep working in between runs.
    public sealed class MarketReadinessGalleryFolderTests : IDisposable {
        private readonly string _gallery = Path.Combine(Path.GetTempPath(), "OfficeIMO-ProofGallery-" + Guid.NewGuid().ToString("N"));

        public void Dispose() {
            if (Directory.Exists(_gallery)) Directory.Delete(_gallery, recursive: true);
        }

        [Fact]
        public void RerunKeepsExistingFilesAndRemovesOnlyRetiredReports() {
            string scenario = Path.Combine(_gallery, "html-import");
            Directory.CreateDirectory(scenario);
            string editedDocument = Path.Combine(scenario, "edited-by-reviewer.docx");
            string reviewNotes = Path.Combine(_gallery, "review-notes.md");
            string retiredReport = Path.Combine(scenario, "openxml-validation.md");
            File.WriteAllText(editedDocument, "edited");
            File.WriteAllText(reviewNotes, "notes");
            File.WriteAllText(retiredReport, "stale");

            MarketReadinessGalleryFolder.RemoveRetiredReports(_gallery, new[] { "html-import", "not-yet-generated" });

            Assert.Equal("edited", File.ReadAllText(editedDocument));
            Assert.Equal("notes", File.ReadAllText(reviewNotes));
            Assert.False(File.Exists(retiredReport));
        }
    }
}
