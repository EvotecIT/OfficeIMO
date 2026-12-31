using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// The ranges that stay editable on a protected worksheet: BrtRangeProtection (MS-XLSB 2.4.751), with BrtRangeProtectionIso
/// (2.4.753) in front of it for a salted password hash.
/// </summary>
internal sealed class XlsbProtectedRangeCodec {
    internal const string ElementName = "protectedRanges";
    internal const int BrtRangeProtection = 536, BrtRangeProtectionIso = 680;
    private const int MaximumRanges = 8191, MaximumNameLength = 255;
    private static readonly string[] Attributes = new[] { "name", "sqref", "password", "securityDescriptor" }.Concat(ExcelProtectionHash.StrongHashAttributes).ToArray();

    private readonly XlsbWorksheetFeatureReader _owner;
    private (string Name, string Ranges, string? Users, XlsbPasswordHash Password)? _strong;
    private OfficeXmlNode _ranges;

    internal XlsbProtectedRangeCodec(XlsbWorksheetFeatureReader owner) => _owner = owner;

    /// <summary>Reads one range. One that can't be read stays a native record.</summary>
    internal bool TryRead(XlsbRecord record) {
        if (record.Type is not (BrtRangeProtection or BrtRangeProtectionIso)) {
            Complete();
            return false;
        }
        try {
            var cursor = new XlsbBinaryCursor(record.Data);
            bool isStrong = record.Type == BrtRangeProtectionIso;
            if (isStrong) Complete();
            uint spinCount = isStrong ? cursor.ReadUInt32() : 0U;
            ushort legacy = isStrong ? (ushort)0 : cursor.ReadUInt16();
            int offset = cursor.Position;
            string ranges = XlsbWorksheetFeatureReader.ReadSqRfX(record.Data, ref offset, _owner.PartName);
            cursor.Skip(offset - cursor.Position);
            string name = cursor.ReadWideString(_owner.Options, MaximumNameLength);
            uint length = cursor.ReadUInt32();
            if (length > cursor.Remaining || ranges.Length == 0 || name.Length == 0) return Keep();
            string? users = null;
            if (length != 0) {
                var descriptor = new byte[length];
                Array.Copy(record.Data, cursor.Position, descriptor, 0, descriptor.Length);
                cursor.Skip(descriptor.Length);
                users = XlsbSecurityDescriptorCodec.Read(descriptor);
                if (users == null) return Keep();
            }
            XlsbPasswordHash password = isStrong ? XlsbPasswordHash.Read(cursor, spinCount) : new XlsbPasswordHash(legacy);
            if (cursor.Remaining != 0) return Keep();
            if (isStrong) {
                _strong = (name, ranges, users, password);
                return true;
            }
            if (_strong is { } strong) {
                _strong = null;
                if (strong.Name != name || strong.Ranges != ranges || strong.Users != users || legacy != 0) return Keep();
                password = strong.Password;
            }
            if (_ranges.IsNone) {
                _ranges = _owner.CreateFeature(ElementName);
                _owner.Sheet.AddFeatureElement(_ranges);
            }
            OfficeXmlNode range = XlsbWorksheetMarkup.Append(_ranges, "protectedRange");
            password.Apply(range, "password");
            range.SetAttribute("sqref", ranges);
            range.SetAttribute("name", name);
            range.SetAttribute("securityDescriptor", users);
            return true;
        } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
            return Keep();
        }
    }

    /// <summary>Called behind the last range: a salted hash needs an ordinary record behind it.</summary>
    internal void Complete() {
        if (_strong != null) Keep();
    }

    private bool Keep() {
        _strong = null;
        _owner.Sheet.HasUnprojectedProtectedRanges = true;
        return false;
    }

    internal static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(OfficeXmlNode worksheet, string sheetName) {
        OfficeXmlNode collection = XlsbWorksheetMarkup.Child(worksheet, ElementName);
        var result = new List<XlsbGeneratedRecord>();
        if (collection.IsNone) return result;
        if (XlsbWorkbookMarkup.UnsupportedAttribute(collection, Array.Empty<string>()) != null) throw Unsupported("content");
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeXmlNode item in collection.Children()) {
            if (!item.Is(OfficeXmlNamespaces.SpreadsheetML, "protectedRange")) throw Unsupported($"content '{item.LocalName}'");
            if (item.FirstChild.Exists) throw Unsupported("content");
            if (XlsbWorkbookMarkup.UnsupportedAttribute(item, Attributes) is string attribute) throw Unsupported($"attribute '{attribute}'");
            string name = item.Attribute("name") ?? string.Empty;
            if (!IsValidName(name) || !names.Add(name))
                throw new NotSupportedException($"The allowed edit range '{name}' on worksheet '{sheetName}' needs a unique name of 1 to {MaximumNameLength} characters that starts with a letter, an underscore or a backslash and has only letters, digits, spaces, underscores, backslashes, periods and question marks.");
            var password = XlsbPasswordHash.FromMarkup(item, "password", $"allowed edit range '{name}' on worksheet '{sheetName}'");
            using var payload = new MemoryStream();
            if (password.Hash != null) {
                XlsbPayloadWriter.WriteUInt32(payload, password.SpinCount);
                WriteRange(payload, item, name, sheetName);
                password.Write(payload);
                result.Add(new XlsbGeneratedRecord(BrtRangeProtectionIso, payload.ToArray()));
                payload.SetLength(0);
            }
            XlsbPayloadWriter.WriteUInt16(payload, password.Legacy);
            WriteRange(payload, item, name, sheetName);
            result.Add(new XlsbGeneratedRecord(BrtRangeProtection, payload.ToArray()));
        }
        return result;

        NotSupportedException Unsupported(string content) => new($"Native XLSB generation does not support allowed edit range {content} on worksheet '{sheetName}'.");
    }

    private static void WriteRange(Stream payload, OfficeXmlNode item, string name, string sheetName) {
        XlsbPayloadWriter.WriteSqRfX(payload, item.Attribute("sqref"), sheetName, "allowed edit", MaximumRanges);
        XlsbPayloadWriter.WriteWideString(payload, name);
        byte[] descriptor = Array.Empty<byte>();
        if (item.Attribute("securityDescriptor") is { Length: > 0 } users && !XlsbSecurityDescriptorCodec.TryWrite(users, out descriptor, out string? reason))
            throw new NotSupportedException($"The users of allowed edit range '{name}' on worksheet '{sheetName}' can't be stored in an XLSB file: {reason}. Accounts of a domain need their full identifier (S-1-5-21-…). Save as .xlsx to keep the range as it is.");
        XlsbPayloadWriter.WriteUInt32(payload, (uint)descriptor.Length);
        payload.Write(descriptor, 0, descriptor.Length);
    }

    private static bool IsValidName(string name) => name.Length is > 0 and <= MaximumNameLength
        && (char.IsLetter(name[0]) || name[0] is '_' or '\\')
        && name.All(static character => character > '\x7F' || char.IsLetterOrDigit(character) || character is '_' or '\\' or ' ' or '.' or '?');
}
