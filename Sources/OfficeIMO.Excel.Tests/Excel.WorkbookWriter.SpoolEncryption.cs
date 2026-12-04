using System.Security.Cryptography;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelWorkbookWriterSpoolEncryptionTests {
    [Fact]
    public void SpoolCounterModeMatchesNistAcrossWritesAndAPartialFinalBlock() {
        // NIST SP 800-38A, F.5.5. Shorten the last block to cover a spool with an unaligned length.
        using Aes aes = Aes.Create();
        aes.Mode = CipherMode.ECB;
        aes.Padding = PaddingMode.None;
        aes.Key = DecodeHex("603deb1015ca71be2b73aef0857d77811f352c073b6108d72d9810a30914dff4");
        aes.IV = DecodeHex("f0f1f2f3f4f5f6f7f8f9fafbfcfdfeff");
        byte[] plaintext = DecodeHex(
            "6bc1bee22e409f96e93d7e117393172aae2d8a571e03ac9c9eb76fac45af8e51" +
            "30c81c46a35ce411e5fbc1191a0a52eff69f2445df4f9b17ad2b41");
        byte[] expected = DecodeHex(
            "601ec313775789a5b7a7f504bbf3d228f443e3ca4d62b59aca84e990cacaf5c5" +
            "2b0930daa23de94ce87017ba2d84988ddfc9c58db67aada613c2dd");

        using var transform = new ExcelSpoolCounterMode(aes);
        var ciphertext = new byte[plaintext.Length];
        // End the first write mid-block so replay must retain the unused keystream.
        const int firstWrite = 23;
        transform.Transform(plaintext.AsSpan(0, firstWrite), ciphertext.AsSpan(0, firstWrite));
        transform.Transform(plaintext.AsSpan(firstWrite), ciphertext.AsSpan(firstWrite));
        Assert.Equal(expected, ciphertext);
    }

    private static byte[] DecodeHex(string hex) =>
        Enumerable.Range(0, hex.Length / 2).Select(index => Convert.ToByte(hex.Substring(index * 2, 2), 16)).ToArray();
}
