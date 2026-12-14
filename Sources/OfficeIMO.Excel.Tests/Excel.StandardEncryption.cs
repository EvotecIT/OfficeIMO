using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OpenMcdf;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    private const string StandardEncryptionPassword = "standard-test";

    // The fixtures were encrypted and verified with an independent ECMA-376 Standard implementation from the
    // independently decrypted Agile plaintext; recovering those exact bytes proves the key derivation and payload.
    [Theory]
    [InlineData(128)]
    [InlineData(192)]
    [InlineData(256)]
    public void StandardEncryption_OpensIndependentFixturesAndSavesAgile(int keyBits) {
        byte[] encrypted = File.ReadAllBytes(StandardEncryptionFixturePath(keyBits));
        byte[] plain = File.ReadAllBytes(EncryptedReaderFixturePath("xlsx", plain: true));
        Assert.Equal(plain, OfficeEncryption.DecryptPackage(encrypted, StandardEncryptionPassword));

        using (ExcelWorkbookDataReader expected = ExcelDocument.OpenReader(plain, new ExcelReaderOptions { HasHeaderRow = false }))
        using (ExcelWorkbookDataReader actual = ExcelDocument.OpenReader(encrypted,
                   new ExcelReaderOptions { HasHeaderRow = false, Password = StandardEncryptionPassword })) {
            Assert.Equal(CaptureEncryptedReader(expected), CaptureEncryptedReader(actual));
        }

        using var source = new MemoryStream(encrypted, writable: false);
        using ExcelDocument document = ExcelDocument.Load(source, new ExcelLoadOptions { Password = StandardEncryptionPassword });
        using ExcelDocument plainDocument = ExcelDocument.Load(new MemoryStream(plain, writable: false));
        Assert.Equal(plainDocument.Sheets.Select(sheet => sheet.Name), document.Sheets.Select(sheet => sheet.Name));
        Assert.Equal(plainDocument.Sheets[0].Cell(1, 1).GetValue<string>(), document.Sheets[0].Cell(1, 1).GetValue<string>());

        using var output = new MemoryStream();
        document.SaveEncrypted(output, StandardEncryptionPassword);
        output.Position = 0;
        using (RootStorage root = RootStorage.Open(output, StorageModeFlags.LeaveOpen))
        using (CfbStream info = root.OpenStream("EncryptionInfo")) {
            byte[] version = new byte[4];
            Assert.Equal(4, info.Read(version, 0, 4));
            Assert.Equal(new byte[] { 4, 0, 4, 0 }, version);
        }
        output.Position = 0;
        using ExcelDocument saved = ExcelDocument.LoadEncrypted(output, StandardEncryptionPassword);
        Assert.Equal(plainDocument.Sheets[0].Cell(1, 1).GetValue<string>(), saved.Sheets[0].Cell(1, 1).GetValue<string>());
    }

    [Fact]
    public void StandardEncryption_RejectsWrongPasswordAsPasswordFailure() {
        byte[] encrypted = File.ReadAllBytes(StandardEncryptionFixturePath(128));

        OfficePasswordException load = Assert.Throws<OfficePasswordException>(() =>
            ExcelDocument.Load(new MemoryStream(encrypted, writable: false), new ExcelLoadOptions { Password = "wrong" }));
        Assert.Equal(OfficePasswordFailureReason.Incorrect, load.Reason);
        OfficePasswordException reader = Assert.Throws<OfficePasswordException>(() =>
            ExcelDocument.OpenEncryptedDataReader(encrypted, "wrong"));
        Assert.Equal(OfficePasswordFailureReason.Incorrect, reader.Reason);
    }

    private static string StandardEncryptionFixturePath(int keyBits) => Path.Combine(
        AppContext.BaseDirectory, "Documents", "ExcelEncryptionCorpus", $"standard-aes{keyBits}.xlsx");
}
