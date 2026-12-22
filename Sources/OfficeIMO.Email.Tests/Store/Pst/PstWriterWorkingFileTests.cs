namespace OfficeIMO.Email.Store.Tests;

public sealed class PstWriterWorkingFileTests {
    [Fact]
    public void A_store_uses_no_working_files_on_disk_until_a_checkpoint_needs_them() {
        InDirectory(directory => {
            string path = Path.Combine(directory, "store.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                for (int index = 0; index < 40; index++) {
                    EmailDocument document = EmailDocument.Create().Subject("Message " + index);
                    document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("reader@example.test")));
                    writer.AddItem(folder, document);
                    // Only the store itself, under the name it has until it is complete.
                    Assert.Single(Directory.GetFiles(directory));
                }
                writer.Complete();
            }
            Assert.Equal(new[] { path }, Directory.GetFiles(directory));
        });
    }

    [Fact]
    public void Content_beyond_the_pages_in_memory_behaves_like_one_file() {
        InDirectory(directory => {
            string path = Path.Combine(directory, "journal");
            const int size = PstWriterWorkingFile.JournalPageSize * 40;
            var random = new Random(7);
            using var expected = new MemoryStream();
            using (var file = new PstWriterWorkingFile(path)) {
                for (int step = 0; step < 2_000; step++) {
                    int offset = random.Next(size);
                    if (step % 100 == 99) {
                        // A rollback takes back the end; what is added after it must not show the old bytes.
                        expected.SetLength(Math.Min(expected.Length, offset));
                        file.SetLength(Math.Min(file.Length, offset));
                    } else if (step % 3 == 0) {
                        AssertSameBytes(expected, file, offset, random.Next(1, 70_000));
                    } else {
                        var bytes = new byte[random.Next(1, 3_000)];
                        random.NextBytes(bytes);
                        expected.Position = file.Position = offset;
                        expected.Write(bytes, 0, bytes.Length);
                        file.Write(bytes, 0, bytes.Length);
                    }
                    Assert.Equal(expected.Length, file.Length);
                }
                Assert.True(File.Exists(path));
                file.PreserveOnDispose();
            }

            Assert.Equal(expected.ToArray(), File.ReadAllBytes(path));
            using (var resumed = new PstWriterWorkingFile(path, resume: true)) {
                AssertSameBytes(expected, resumed, 0, checked((int)expected.Length));
            }
            Assert.Empty(Directory.GetFiles(directory));
        });
    }

    private static void AssertSameBytes(Stream expected, Stream actual, int offset, int count) {
        expected.Position = actual.Position = offset;
        var expectedBytes = new byte[count];
        var actualBytes = new byte[count];
        Assert.Equal(expected.Read(expectedBytes, 0, count), actual.Read(actualBytes, 0, count));
        Assert.Equal(expectedBytes, actualBytes);
    }

    private static void InDirectory(Action<string> test) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pst-working-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            test(directory);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
