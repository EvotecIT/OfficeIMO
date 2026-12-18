using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        private static DocumentProtection? ReadSavedProtection(byte[] bytes) {
            using var stream = new MemoryStream(bytes);
            using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
            return package.MainDocumentPart!.DocumentSettingsPart!.Settings!.GetFirstChild<DocumentProtection>();
        }

        [Fact]
        public void ProtectionPasswordVerifiesIsoAttributesHashedFromThePasswordItself() {
            // An ISO verifier as ISO/IEC 29500 describes it: the salt, then the UTF-16LE password, iterated with a
            // little-endian counter.
            byte[] salt = Enumerable.Range(1, 16).Select(value => (byte)value).ToArray();
            byte[] hash;
            using (var sha = System.Security.Cryptography.SHA512.Create()) {
                hash = sha.ComputeHash(salt.Concat(System.Text.Encoding.Unicode.GetBytes("Zażółć123")).ToArray());
                for (int iteration = 0; iteration < 1000; iteration++) hash = sha.ComputeHash(hash.Concat(BitConverter.GetBytes(iteration)).ToArray());
            }
            using var stream = new MemoryStream();
            using (WordDocument created = WordDocument.Create(stream)) {
                created.AddParagraph("Protected");
                created.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, true)) {
                Settings settings = package.MainDocumentPart!.DocumentSettingsPart!.Settings!;
                settings.PrependChild(new DocumentProtection {
                    Edit = DocumentProtectionValues.ReadOnly, Enforcement = true, AlgorithmName = "SHA-512",
                    HashValue = Convert.ToBase64String(hash), SaltValue = Convert.ToBase64String(salt), SpinCount = 1000
                });
            }
            stream.Position = 0;

            using WordDocument document = WordDocument.Load(stream);
            Assert.True(document.Settings.VerifyProtectionPassword("Zażółć123"));
            Assert.False(document.Settings.VerifyProtectionPassword("Zazolc123"));
        }

        [Fact]
        public void ProtectionKeepsItsTypeWhenThePasswordChangesAndStoresSha512Hash() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Protected");
            document.Settings.Protect(new WordProtectionOptions { Password = "Test123" });
            document.Settings.Protect(new WordProtectionOptions { Type = WordDocumentProtectionType.Comments });
            document.Settings.Protect(new WordProtectionOptions { Type = WordDocumentProtectionType.Comments, Password = "UpdatedProtection" });
            byte[] bytes = document.ToBytes();

            DocumentProtection protection = Assert.IsType<DocumentProtection>(ReadSavedProtection(bytes));
            Assert.Equal(DocumentProtectionValues.Comments, protection.Edit!.Value);
            Assert.True(protection.Enforcement!.Value);
            // The form Word writes: SHA-512 (algorithm 14) over Word's legacy key.
            Assert.Equal(14, protection.CryptographicAlgorithmSid!.Value);
            Assert.Equal(100000U, protection.CryptographicSpinCount!.Value);
            Assert.Equal(64, Convert.FromBase64String(protection.Hash!.Value!).Length);
            Assert.Equal(16, Convert.FromBase64String(protection.Salt!.Value!).Length);
            Assert.Null(protection.HashValue);
            Assert.Null(protection.AlgorithmName);

            using (WordDocument reloaded = WordDocument.Load(new MemoryStream(bytes))) {
                Assert.Equal(WordDocumentProtectionType.Comments, reloaded.Settings.ProtectionType);
                Assert.True(reloaded.Settings.HasProtectionPassword);
                Assert.True(reloaded.Settings.VerifyProtectionPassword("UpdatedProtection"));
                Assert.False(reloaded.Settings.VerifyProtectionPassword("Test123"));
                Assert.Empty(reloaded.ValidateDocument());

                // Clearing the password keeps the restriction.
                reloaded.Settings.Protect(new WordProtectionOptions { Type = WordDocumentProtectionType.Comments, Password = string.Empty });
                bytes = reloaded.ToBytes();
            }
            protection = Assert.IsType<DocumentProtection>(ReadSavedProtection(bytes));
            Assert.Equal(DocumentProtectionValues.Comments, protection.Edit!.Value);
            Assert.Null(protection.Hash);
            using (WordDocument reloaded = WordDocument.Load(new MemoryStream(bytes))) {
                Assert.Equal(WordDocumentProtectionType.Comments, reloaded.Settings.ProtectionType);
                Assert.False(reloaded.Settings.HasProtectionPassword);
                reloaded.Settings.Unprotect();
                bytes = reloaded.ToBytes();
            }
            Assert.Null(ReadSavedProtection(bytes));

            using WordDocument readOnly = WordDocument.Load(new MemoryStream(bytes), new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            Assert.Throws<IOException>(() => readOnly.Settings.Protect(new WordProtectionOptions { Password = "ReadOnlyProtection" }));
        }

        [Fact]
        public void LegacySha1RestrictionPasswordIsVerifiedAndReplacedOnChange() {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            var fixture = new MemoryStream();
            using (FileStream file = File.OpenRead(Path.Combine(_directoryDocuments, "EmptyDocument.docx"))) file.CopyTo(fixture);
            using (var package = new ZipArchive(fixture, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = package.GetEntry("word/settings.xml")!;
                XDocument xml;
                using (Stream input = entry.Open()) xml = XDocument.Load(input);
                xml.Root!.Elements(w + "documentProtection").Remove();
                // A Word 2007 style SHA-1 hash of "Test123" with 50,000 iterations.
                xml.Root.AddFirst(new XElement(w + "documentProtection",
                    new XAttribute(w + "edit", "forms"), new XAttribute(w + "enforcement", "true"),
                    new XAttribute(w + "cryptProviderType", "rsaFull"), new XAttribute(w + "cryptAlgorithmClass", "hash"),
                    new XAttribute(w + "cryptAlgorithmType", "typeAny"), new XAttribute(w + "cryptAlgorithmSid", "4"),
                    new XAttribute(w + "cryptSpinCount", "50000"),
                    new XAttribute(w + "hash", "dEJSiQdgAf3CyLjFqvMrpk4q4rA="),
                    new XAttribute(w + "salt", "N+6X8oFxTpJsnXKAhPguZg==")));
                entry.Delete();
                using Stream output = package.CreateEntry("word/settings.xml").Open();
                xml.Save(output, SaveOptions.DisableFormatting);
            }
            fixture.Position = 0;

            using WordDocument document = WordDocument.Load(fixture);
            Assert.True(document.Settings.HasProtectionPassword);
            Assert.True(document.Settings.VerifyProtectionPassword("Test123"));
            Assert.False(document.Settings.VerifyProtectionPassword("test123"));

            document.Settings.Protect(new WordProtectionOptions { Type = WordDocumentProtectionType.Forms, Password = "Replaced" });
            DocumentProtection protection = Assert.IsType<DocumentProtection>(ReadSavedProtection(document.ToBytes()));
            Assert.Equal(DocumentProtectionValues.Forms, protection.Edit!.Value);
            Assert.Equal(14, protection.CryptographicAlgorithmSid!.Value);
            Assert.Equal(100000U, protection.CryptographicSpinCount!.Value);
            Assert.NotEqual("dEJSiQdgAf3CyLjFqvMrpk4q4rA=", protection.Hash!.Value);
            Assert.True(document.Settings.VerifyProtectionPassword("Replaced"));
        }

        [Fact]
        public void RestrictionWithoutPasswordKeepsEditableRegionsForEveryoneAndNamedEditors() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Locked heading");
            WordParagraph open = document.AddParagraph("Open to everyone");
            WordParagraph first = document.AddParagraph("Alice writes this");
            WordParagraph second = document.AddParagraph("and this");
            document.Settings.Protect(new WordProtectionOptions { Type = WordDocumentProtectionType.ReadOnly });
            open.GetRange().AddEditableRegion();
            first.GetRange().ExtendTo(second.GetRange()).AddEditableRegion(@"CONTOSO\alice");
            byte[] bytes = document.ToBytes();

            DocumentProtection protection = Assert.IsType<DocumentProtection>(ReadSavedProtection(bytes));
            Assert.Equal(DocumentProtectionValues.ReadOnly, protection.Edit!.Value);
            Assert.True(protection.Enforcement!.Value);
            Assert.Null(protection.HashValue);
            using (var stream = new MemoryStream(bytes))
            using (WordprocessingDocument package = WordprocessingDocument.Open(stream, false)) {
                Body body = package.MainDocumentPart!.Document!.Body!;
                List<PermStart> starts = body.Descendants<PermStart>().ToList();
                Assert.Equal(2, starts.Count);
                Assert.Equal(RangePermissionEditingGroupValues.Everyone, starts[0].EditorGroup!.Value);
                Assert.Equal(@"CONTOSO\alice", starts[1].Ed!.Value);
                Assert.NotEqual(starts[0].Id!.Value, starts[1].Id!.Value);
                Assert.Equal(starts.Select(start => start.Id!.Value), body.Descendants<PermEnd>().Select(end => end.Id!.Value));
            }

            using (WordDocument reloaded = WordDocument.Load(new MemoryStream(bytes))) {
                Assert.Equal(WordDocumentProtectionType.ReadOnly, reloaded.Settings.ProtectionType);
                Assert.False(reloaded.Settings.HasProtectionPassword);
                IReadOnlyList<WordEditableRegion> regions = reloaded.EditableRegions;
                Assert.Equal(2, regions.Count);
                Assert.True(regions[0].IsEditableByEveryone);
                Assert.Equal("Open to everyone", regions[0].Text);
                Assert.Equal(@"CONTOSO\alice", regions[1].Editor);
                Assert.Equal("Alice writes this\nand this", regions[1].Text);
                Assert.Empty(reloaded.ValidateDocument());

                regions[0].Remove();
                bytes = reloaded.ToBytes();
            }
            using WordDocument edited = WordDocument.Load(new MemoryStream(bytes));
            WordEditableRegion remaining = Assert.Single(edited.EditableRegions);
            Assert.Equal(@"CONTOSO\alice", remaining.Editor);
            Assert.Equal("Open to everyone", edited.Paragraphs[1].Text);
        }
    }
}
