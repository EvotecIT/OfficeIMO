using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using Xunit;

namespace OfficeIMO.Shared.Tests {
    public sealed class OfficeFileCommitGuardedReplacementTests {
        [Fact]
        public void Rejected_displaced_entry_keeps_its_identity_and_contents() {
            string directory = Path.Combine(Path.GetTempPath(), "officeimo-replace-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try {
                string destination = Path.Combine(directory, "document");
                File.WriteAllText(destination, "original bytes");
                string identity = OfficePathIdentity.GetPhysicalIdentityKey(destination);
                string staged = OfficeFileCommit.StageAllBytes(destination, System.Text.Encoding.UTF8.GetBytes("converted bytes"));

                bool published = OfficeFileCommit.TryCommitTemporaryFileWithDisplacedValidation(staged, destination, displaced => {
                    Assert.False(File.Exists(destination));
                    Assert.Equal(identity, OfficePathIdentity.GetPhysicalIdentityKey(displaced));
                    return false;
                }, _ => throw new InvalidOperationException("A rejected destination cannot be finalized."));

                Assert.False(published);
                OfficeFileCommit.DeleteIfExists(staged);
                Assert.Equal("original bytes", File.ReadAllText(destination));
                Assert.Equal(identity, OfficePathIdentity.GetPhysicalIdentityKey(destination));
                Assert.Equal(new[] { destination }, Directory.GetFileSystemEntries(directory));
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }

        [Fact]
        public void Rejected_replacement_keeps_a_concurrent_write_and_the_displaced_original() {
            string directory = Path.Combine(Path.GetTempPath(), "officeimo-replace-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try {
                string destination = Path.Combine(directory, "document");
                File.WriteAllText(destination, "original bytes");
                string staged = OfficeFileCommit.StageAllBytes(destination, System.Text.Encoding.UTF8.GetBytes("converted bytes"));

                var error = Assert.Throws<IOException>(() => OfficeFileCommit.TryCommitTemporaryFileWithDisplacedValidation(staged, destination, _ => {
                    File.WriteAllText(destination, "concurrent output");
                    return false;
                }, _ => throw new InvalidOperationException("A rejected destination cannot be finalized.")));

                OfficeFileCommit.DeleteIfExists(staged);
                Assert.Equal("concurrent output", File.ReadAllText(destination));
                string retained = Assert.Single(Directory.GetFiles(directory), path => path != destination);
                Assert.Equal("original bytes", File.ReadAllText(retained));
                Assert.Contains(retained, error.Message);
            } finally {
                Directory.Delete(directory, recursive: true);
            }
        }
    }
}
