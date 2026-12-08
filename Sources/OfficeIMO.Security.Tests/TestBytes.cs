using System.Globalization;
using Org.BouncyCastle.Asn1.X509;
using Org.BouncyCastle.Security;
using Org.BouncyCastle.X509;

namespace OfficeIMO.Security.Tests;

// Helpers for APIs .NET Framework does not have, so the same tests run on every target.
internal static class TestBytes {
    public static byte[] FromHex(string hex) {
        var bytes = new byte[hex.Length / 2];
        for (int index = 0; index < bytes.Length; index++) {
            bytes[index] = byte.Parse(hex.Substring(index * 2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        }
        return bytes;
    }

    public static byte[] Sha256(byte[] data) {
        using SHA256 sha = SHA256.Create();
        return sha.ComputeHash(data);
    }

    public static byte[] SubjectPublicKeyInfo(RSA rsa) =>
        SubjectPublicKeyInfoFactory.CreateSubjectPublicKeyInfo(DotNetUtilities.GetRsaPublicKey(rsa)).GetEncoded();

    public static byte[] RsaPublicKey(RSA rsa) {
        RSAParameters parameters = rsa.ExportParameters(false);
        return new RsaPublicKeyStructure(
            new Org.BouncyCastle.Math.BigInteger(1, parameters.Modulus),
            new Org.BouncyCastle.Math.BigInteger(1, parameters.Exponent)).GetEncoded();
    }

    public static async Task<T> WithTimeout<T>(Task<T> task, TimeSpan timeout) {
        if (await Task.WhenAny(task, Task.Delay(timeout)).ConfigureAwait(false) != task) {
            throw new TimeoutException("The operation did not finish within " + timeout + ".");
        }
        return await task.ConfigureAwait(false);
    }
}
