using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// The password to modify and the read-only recommendation of a workbook: BrtFileSharing (MS-XLSB 2.4.674), with
/// BrtFileSharingIso (2.4.675) in front of it for a salted hash.
/// </summary>
internal sealed record XlsbWriteReservation(bool ReadOnlyRecommended, string? UserName, XlsbPasswordHash Password) {
    internal const string ElementName = "fileSharing";
    private const int BrtFileVersion = 128, BrtBeginBook = 131, BrtFileSharing = 548, BrtFileSharingIso = 676, MaximumNameLength = 54;
    private static readonly string[] Attributes = new[] { "readOnlyRecommended", "userName", "reservationPassword" }.Concat(ExcelProtectionHash.StrongHashAttributes).ToArray();

    /// <summary>Reads one of the two records. Returns false when it stays a native record because it can't be read.</summary>
    internal static bool TryRead(XlsbRecord record, XlsbWorkbook workbook) {
        if (record.Type is not (BrtFileSharing or BrtFileSharingIso)) return false;
        try {
            var cursor = new XlsbBinaryCursor(record.Data);
            uint spinCount = record.Type == BrtFileSharingIso ? cursor.ReadUInt32() : 0U;
            bool readOnly = cursor.ReadUInt16() != 0;
            ushort legacy = record.Type == BrtFileSharing ? cursor.ReadUInt16() : (ushort)0;
            string? name = XlsbBinaryValueReader.ReadNullableWideString(cursor, MaximumNameLength);
            var password = record.Type == BrtFileSharingIso ? XlsbPasswordHash.Read(cursor, spinCount) : new XlsbPasswordHash(legacy);
            var read = new XlsbWriteReservation(readOnly, string.IsNullOrEmpty(name) ? null : name, password);
            XlsbWriteReservation? strong = workbook.WriteReservation;
            bool repeats = strong != null && record.Type == BrtFileSharing && strong.Password.Hash != null && (strong with { Password = read.Password }) == read && legacy == 0;
            if (cursor.Remaining == 0 && !workbook.HasUnreadableWriteReservation && (strong == null || repeats)) {
                workbook.WriteReservation ??= read;
                return true;
            }
        } catch (Exception exception) when (exception is InvalidDataException or EndOfStreamException) {
        }
        workbook.HasUnreadableWriteReservation = true;
        workbook.WriteReservation = null;
        return false;
    }

    internal static void Apply(OfficeXmlNode workbook, XlsbWriteReservation? source) {
        if (source == null) return;
        OfficeXmlNode element = XlsbWorkbookMarkup.Add(workbook, ElementName);
        if (source.ReadOnlyRecommended) element.SetBooleanAttribute("readOnlyRecommended", true);
        element.SetAttribute("userName", source.UserName);
        source.Password.Apply(element, "reservationPassword");
    }

    internal static XlsbWriteReservation? FromMarkup(OfficeXmlNode workbook) {
        OfficeXmlNode element = XlsbWorkbookMarkup.Child(workbook, ElementName);
        if (element.IsNone) return null;
        if (element.FirstChild.Exists || XlsbWorkbookMarkup.UnsupportedAttribute(element, Attributes) != null)
            throw new NotSupportedException("The write reservation of the workbook has content that an XLSB file can't hold.");
        string? name = element.Attribute("userName");
        if (name?.Length > MaximumNameLength) throw new NotSupportedException($"The user name of a write reservation can have at most {MaximumNameLength} characters in an XLSB file.");
        return new XlsbWriteReservation(XlsbWorkbookMarkup.ReadBoolean(element, "readOnlyRecommended") == true, string.IsNullOrEmpty(name) ? null : name,
            XlsbPasswordHash.FromMarkup(element, "reservationPassword", "the write reservation"));
    }

    internal void Write(Stream output) {
        using var payload = new MemoryStream();
        if (Password.Hash != null) {
            XlsbPayloadWriter.WriteUInt32(payload, Password.SpinCount);
            XlsbPayloadWriter.WriteUInt16(payload, ReadOnlyRecommended ? (ushort)1 : (ushort)0);
            XlsbPayloadWriter.WriteNullableWideString(payload, UserName);
            Password.Write(payload);
            XlsbRecordWriter.Write(output, BrtFileSharingIso, payload.ToArray());
            payload.SetLength(0);
        }
        XlsbPayloadWriter.WriteUInt16(payload, ReadOnlyRecommended ? (ushort)1 : (ushort)0);
        XlsbPayloadWriter.WriteUInt16(payload, Password.Legacy);
        XlsbPayloadWriter.WriteNullableWideString(payload, UserName);
        XlsbRecordWriter.Write(output, BrtFileSharing, payload.ToArray());
    }

    /// <summary>Replaces the write reservation of a loaded workbook part when it changed.</summary>
    internal static byte[] Rewrite(ExcelDocument document, XlsbWorkbook source, byte[] original, long maximumBytes) {
        byte[] result = original;
        XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.WriteReservation, null, () => {
            XlsbWriteReservation? current = FromMarkup(XlsbWorkbookMarkup.Root(document));
            if (current == source.WriteReservation) return;
            if (source.HasUnreadableWriteReservation) throw new NotSupportedException("The write reservation of the loaded XLSB file can't be read, so it can't be changed. Save as .xlsx.");
            using var input = new MemoryStream(original, writable: false);
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            bool written = current == null;
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(input)) {
                if (!written && record.Type is not (BrtBeginBook or BrtFileVersion)) {
                    current!.Write(output);
                    written = true;
                }
                if (record.Type is not (BrtFileSharing or BrtFileSharingIso)) XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
            result = output.ToArray();
        });
        return result;
    }
}
