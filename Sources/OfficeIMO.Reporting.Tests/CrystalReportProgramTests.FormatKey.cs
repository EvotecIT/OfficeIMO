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

    [Fact]
    public void NarrowSnapshotKeepsUncompressedStringBeforeAPackedString() {
        const int width = 17;
        const int packed = 11;
        byte[] iv = [232, 3, 0, 0, 1, 0, 0, 0, width, 0, 0, 0, 0, 0, 0, 0];
        byte[] logical = [2, 0, 1, 0, 0, 0, width, 0, 0, 0, 232, 3, 0, 0, .. new byte[6], 3,
            .. System.Text.Encoding.Unicode.GetBytes("AB\0Z\0")];
        byte[] encrypted = Encrypt(OfficeZlibCodec.Compress(logical), SyntheticFormatKey, iv);
        byte[] Saved(ushort tag, params byte[][] payload) {
            byte[] record = Record(tag, payload);
            record[2] = tag == 0x006d ? (byte)8 : (byte)7;
            record[3] = tag == 0x006d ? (byte)0 : (byte)1;
            return record;
        }
        byte[] SavedField(string field, int ordinal, int offset) => Saved(7, Saved(0x41,
            Saved(0x40, Reference(field, 0, ordinal), Word(ordinal)), Word(0), Word(offset)));
        static byte[] Declared(string name, int capacity) => Record(0x73, Record(0x72, Record(0x71,
            Name(name), [11], Word(capacity), Dword(1), [0], Dword(2 * capacity))));
        var limits = new OfficeLegacyImportLimits();
        CrystalSavedIndexCatalog Catalog(int end) {
            byte[] batch = Saved(0x6d, Dword(1), Dword(packed), Dword(0), Dword(encrypted.Length),
                Word(3), Dword(width), Dword(0), Dword(end), new byte[10]);
            return CrystalSavedIndexCatalog.Read([.. Declared("First", 3), .. Declared("Second", 5)], [
                .. SavedField("Items.First", 0, 1), .. SavedField("Items.Second", 1, 7),
                .. Saved(0x2d, Word(width), new byte[4], Dword(1), new byte[12], Dword(3), new byte[26],
                    Dword(encrypted.Length), new byte[32], Word(1), new byte[6], batch)
            ], limits, default);
        }
        using var snapshot = new MemoryStream(encrypted);
        using var rows = CrystalSavedIndex.Read(snapshot, Catalog(packed), SyntheticFormatKey, limits, 0, default);
        Assert.Equal("AB", rows.Rows[0]["Items.First"]);
        Assert.Equal("Z", rows.Rows[0]["Items.Second"]);
        Assert.Throws<InvalidDataException>(() => Catalog(packed + 1));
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
