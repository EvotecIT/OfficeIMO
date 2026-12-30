using System.Globalization;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// The password of a write reservation or an allowed edit range: the 16-bit hash of older Excel versions, or a salted hash
/// (IsoPasswordData, MS-XLSB 2.5.83) that a second record in front of the ordinary one holds.
/// </summary>
/// <param name="Legacy">The 16-bit hash, or 0 for none.</param>
/// <param name="SpinCount">The number of hash iterations.</param>
/// <param name="Hash">The salted hash in Base64, or null for none.</param>
/// <param name="Salt">The salt in Base64.</param>
/// <param name="Algorithm">The name of the hash algorithm.</param>
internal sealed record XlsbPasswordHash(ushort Legacy, uint SpinCount = 0U, string? Hash = null, string? Salt = null, string? Algorithm = null) {
    private const uint MaximumSpinCount = 10_000_000;
    internal static readonly string[] Attributes = { "algorithmName", "hashValue", "saltValue", "spinCount" };

    /// <summary>Reads an IsoPasswordData structure.</summary>
    internal static XlsbPasswordHash Read(XlsbBinaryCursor cursor, uint spinCount) {
        string hash = Convert.ToBase64String(ReadBuffer(cursor)), salt = Convert.ToBase64String(ReadBuffer(cursor));
        string? algorithm = XlsbBinaryValueReader.ReadNullableWideString(cursor, 65_535);
        if (hash.Length == 0 || spinCount > MaximumSpinCount) throw new InvalidDataException("An XLSB password hash is damaged.");
        return new XlsbPasswordHash(0, spinCount, hash, salt.Length == 0 ? null : salt, algorithm);
    }

    internal void Write(Stream output) {
        WriteBuffer(output, Hash!);
        WriteBuffer(output, Salt);
        XlsbPayloadWriter.WriteNullableWideString(output, Algorithm);
    }

    internal void Apply(OfficeXmlNode element, string legacyAttribute) {
        if (Legacy != 0) element.SetAttribute(legacyAttribute, Legacy.ToString("X4", CultureInfo.InvariantCulture));
        if (Hash == null) return;
        element.SetAttribute("algorithmName", Algorithm);
        element.SetAttribute("hashValue", Hash);
        element.SetAttribute("saltValue", Salt);
        element.SetUInt32Attribute("spinCount", SpinCount);
    }

    /// <summary>Reads the password attributes of an element; throws when the XLSB records can't hold them.</summary>
    internal static XlsbPasswordHash FromMarkup(OfficeXmlNode element, string legacyAttribute, string owner) {
        if (!XlsbWorkbookProtectionProjector.TryParsePassword(element.Attribute(legacyAttribute), out ushort legacy)) throw Unsupported();
        string? hash = element.Attribute("hashValue"), salt = element.Attribute("saltValue"), algorithm = element.Attribute("algorithmName");
        uint spinCount = XlsbWorkbookMarkup.ReadUInt32(element, "spinCount") ?? 0U;
        if (string.IsNullOrEmpty(hash)) {
            if (!string.IsNullOrEmpty(salt) || !string.IsNullOrEmpty(algorithm)) throw Unsupported();
            return new XlsbPasswordHash(legacy);
        }
        // The two records are read as one only while the ordinary one has no hash.
        if (legacy != 0 || spinCount > MaximumSpinCount) throw Unsupported();
        try {
            return new XlsbPasswordHash(0, spinCount, Normalize(hash!), string.IsNullOrEmpty(salt) ? null : Normalize(salt!), algorithm);
        } catch (FormatException) {
            throw Unsupported();
        }

        static string Normalize(string value) => Convert.ToBase64String(Convert.FromBase64String(value));

        NotSupportedException Unsupported() => new($"The password hash of {owner} can't be written to an XLSB file. Set the password again or save as .xlsx.");
    }

    private static byte[] ReadBuffer(XlsbBinaryCursor cursor) {
        uint length = cursor.ReadUInt32();
        if (length > (uint)cursor.Remaining) throw new InvalidDataException("An XLSB password hash is cut off.");
        return cursor.ReadBytes((int)length);
    }

    private static void WriteBuffer(Stream output, string? base64) {
        byte[] content = base64 == null ? Array.Empty<byte>() : Convert.FromBase64String(base64);
        XlsbPayloadWriter.WriteUInt32(output, (uint)content.Length);
        output.Write(content, 0, content.Length);
    }
}
