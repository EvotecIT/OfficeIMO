using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private static readonly byte[] SyntheticFormatKey = Enumerable.Range(1, 16).Select(value => (byte)(value * 11)).ToArray();

    [Fact]
    public void EncryptedCrystalDefinitionWithoutAFormatKeyIsRefusedAndReportedAsBlocked() {
        using var file = new MemoryStream(EncryptedReport(SyntheticFormatKey));

        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(file, [], false, 240));
        Assert.Equal("CRYSTAL_FORMAT_KEY_REQUIRED", failure.Code);

        file.Position = 0;
        Assert.True(CrystalReportImport.InspectContainer(file).IsEncrypted);
        file.Position = 0;
        var entry = new ReportEstateEntry("protected.rpt", "Crystal Reports", null, CrystalReportImport.EstateFormat.Inspect(file, default));
        Assert.Equal(ReportEstateStatus.Blocked, entry.Finding?.Status);
        Assert.Equal("CRYSTAL_ESTATE_PROTECTED_DEFINITION", entry.Finding?.Code);
    }

    [Fact]
    public void PlaintextCrystalReportWithoutSavedRecordsReportsMissingDataRatherThanAKey() {
        using var file = BasicPrintCounterReport();

        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(file, [], useSavedData: true, 240));

        Assert.Equal("CRYSTAL_SAVED_DATA_MISSING", failure.Code);
    }

    [Fact]
    public void PublicFormatKeyOptionReadsAnEncryptedCrystalDefinition() {
        byte[] supplied = (byte[])SyntheticFormatKey.Clone();
        var options = new CrystalReportOptions { FormatKey = supplied };
        supplied[0] ^= 0xff;
        Assert.Equal(SyntheticFormatKey, options.FormatKey);
        Assert.Throws<ArgumentException>(() => options.FormatKey = new byte[15]);

        using var file = new MemoryStream(EncryptedReport(SyntheticFormatKey));
        var entry = new ReportEstateEntry("protected.rpt", "Crystal Reports", null,
            CrystalReportImport.CreateEstateFormat(options).Inspect(file, default));

        Assert.Null(entry.Finding);
        Assert.Equal(ReportEstateStatus.DefinitionCompiled, entry.Readiness[ReportOutputs.TabularXlsx].Status);
    }

    private static byte[] EncryptedReport(byte[] key) {
        byte[] source = PrinterPageDefinition(1, 9, "", 11904, 16836, 100, 2, [], 2);
        byte[] iv = Enumerable.Range(0, 16).Select(value => (byte)(0xa0 + value)).ToArray();
        byte[] payload = Encrypt(OfficeZlibCodec.Compress(source), key, iv);
        byte[] contents = [0xa4, 0, 0xff, 0xff, 7, 0, 0, 22, 0, 1, 1, 0, 0, 0, .. iv, .. payload];
        return OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", contents),
            new OfficeCompoundStream("ReportInfo", [0])
        ]);
    }

    // Inverse of the reader's word-reversed full-block ciphertext feedback.
    private static byte[] Encrypt(byte[] plain, byte[] key, byte[] iv) {
        using var aes = Aes.Create();
        aes.Mode = CipherMode.ECB;
        aes.Padding = PaddingMode.None;
        using var cipher = aes.CreateEncryptor(key, null);
        byte[] output = new byte[plain.Length];
        byte[] feedback = new byte[16];
        byte[] keystream = new byte[16];
        for (int i = 0; i < 16; i++) feedback[i ^ 3] = iv[i];
        for (int offset = 0; offset < plain.Length; offset += 16) {
            cipher.TransformBlock(feedback, 0, 16, keystream, 0);
            for (int i = 0; i < 16 && offset + i < plain.Length; i++) {
                output[offset + i] = (byte)(plain[offset + i] ^ keystream[i ^ 3]);
                feedback[i ^ 3] = output[offset + i];
            }
        }
        return output;
    }
}
