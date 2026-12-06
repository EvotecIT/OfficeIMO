using OfficeIMO.Core.Internal;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class OfficeFileCommitDirectoryMoveTests : IDisposable {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-move-" + Guid.NewGuid().ToString("N"));

        public OfficeFileCommitDirectoryMoveTests() => Directory.CreateDirectory(_root);

        public void Dispose() {
            if (Directory.Exists(_root)) Directory.Delete(_root, recursive: true);
        }

        [Fact]
        public void AMoveRefusedWhileAFileIsBrieflyHeldSucceedsOnceItIsReleased() {
            string source = Directory.CreateDirectory(Path.Combine(_root, "staging")).FullName;
            File.WriteAllText(Path.Combine(source, "data.txt"), "payload");
            string destination = Path.Combine(_root, "published");
            int attempts = 0;

            OfficeFileCommit.RetryDirectoryMove(() => {
                if (++attempts < 3) throw new IOException("Access to the path is denied.");
                Directory.Move(source, destination);
            }, source, destination, pauseUnitMilliseconds: 1);

            Assert.Equal(3, attempts);
            Assert.Equal("payload", File.ReadAllText(Path.Combine(destination, "data.txt")));
        }

        [Fact]
        public void AnOccupiedDestinationFailsWithoutRetrying() {
            string source = Directory.CreateDirectory(Path.Combine(_root, "staging")).FullName;
            string destination = Directory.CreateDirectory(Path.Combine(_root, "published")).FullName;
            int attempts = 0;

            Assert.Throws<IOException>(() => OfficeFileCommit.RetryDirectoryMove(() => {
                attempts++;
                throw new IOException("Cannot create a file when that file already exists.");
            }, source, destination, pauseUnitMilliseconds: 1));

            Assert.Equal(1, attempts);
        }

        [Fact]
        public void AMoveThatKeepsFailingGivesUpAfterTenAttempts() {
            string source = Directory.CreateDirectory(Path.Combine(_root, "staging")).FullName;
            string destination = Path.Combine(_root, "published");
            int attempts = 0;

            Assert.Throws<UnauthorizedAccessException>(() => OfficeFileCommit.RetryDirectoryMove(() => {
                attempts++;
                throw new UnauthorizedAccessException();
            }, source, destination, pauseUnitMilliseconds: 1));

            Assert.Equal(10, attempts);
            Assert.True(Directory.Exists(source));
        }
    }
}
