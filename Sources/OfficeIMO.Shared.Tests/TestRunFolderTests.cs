using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class TestRunFolderTests {
    [Fact]
    public void TemporaryFilesOfTestsAreWrittenToTheRunFolder() {
        string file = Path.GetTempFileName();

        Assert.Equal(TestRunFolder.Path, Path.GetDirectoryName(file));
    }

    [Fact]
    public void OnlyOldFoldersOfTestRunsAreDeleted() {
        string parent = TestRunFolder.CreateDirectory();
        string old = Directory.CreateDirectory(Path.Combine(parent, "oit-0a1b2")).FullName;
        string recent = Directory.CreateDirectory(Path.Combine(parent, "oit-3c4d5")).FullName;
        string other = Directory.CreateDirectory(Path.Combine(parent, "oit-reports")).FullName;
        string locked = Path.Combine(Directory.CreateDirectory(Path.Combine(old, "saved")).FullName, "read-only.docx");
        File.WriteAllText(locked, "content");
        File.SetAttributes(locked, FileAttributes.ReadOnly);
        DateTime now = DateTime.UtcNow;
        Directory.SetLastWriteTimeUtc(old, now.AddDays(-2));
        Directory.SetLastWriteTimeUtc(other, now.AddDays(-2));

        TestRunFolder.DeleteAbandoned(parent, now);

        Assert.False(Directory.Exists(old));
        Assert.True(Directory.Exists(recent));
        Assert.True(Directory.Exists(other));
    }
}
