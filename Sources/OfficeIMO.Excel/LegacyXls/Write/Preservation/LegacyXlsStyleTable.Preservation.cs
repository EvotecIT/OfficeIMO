using OfficeIMO.Excel.LegacyXls.Biff;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsStyleTable {
        internal static LegacyXlsStyleTable CreatePreserving(ExcelDocument document, IReadOnlyList<ExcelSheet> sheets,
            LegacyXlsFontTable fonts, IReadOnlyList<BiffRecord> source, IEnumerable<uint> referencedStyleIndexes) {
            var generated = Create(document, sheets, fonts, referencedStyleIndexes);
            int nativeCount = source.Count(record => record.Type == 0x00e0);
            var nativeFormats = source.Where(record => record.Type == 0x041e).ToDictionary(
                record => BiffRecordReader.ReadUInt16(record.Payload, 0), record => record.Payload);
            var remap = new Dictionary<ushort, ushort>();
            var formats = new List<byte[]>();
            foreach (byte[] format in generated.FormatRecords) {
                ushort index = BiffRecordReader.ReadUInt16(format, 0);
                if (nativeFormats.TryGetValue(index, out byte[]? native)) {
                    if (native.SequenceEqual(format)) continue;
                    ushort replacement = 164;
                    while (nativeFormats.ContainsKey(replacement)) replacement = checked((ushort)(replacement + 1));
                    var renamed = (byte[])format.Clone(); renamed[0] = (byte)replacement; renamed[1] = (byte)(replacement >> 8);
                    remap.Add(index, replacement); nativeFormats.Add(replacement, renamed); formats.Add(renamed);
                } else { nativeFormats.Add(index, format); formats.Add(format); }
            }
            int required = BuildRequiredStyleXfPayloads().Count;
            var appended = generated.CellFormatRecords.Skip(required).Select(bytes => (byte[])bytes.Clone()).ToArray();
            foreach (byte[] xf in appended) {
                if (remap.TryGetValue(BiffRecordReader.ReadUInt16(xf, 2), out ushort replacement)) {
                    xf[2] = (byte)replacement; xf[3] = (byte)(replacement >> 8);
                }
            }
            var known = new Dictionary<string, ushort>(StringComparer.Ordinal);
            // A native format with an XFExt record looks different from a new one with the same XF record.
            var extended = new HashSet<ushort>(source.Where(record => record.Type == LegacyXlsStyleExtensions.ExtensionRecord && record.Payload.Length >= 16)
                .Select(record => BiffRecordReader.ReadUInt16(record.Payload, 14)));
            ushort nativeIndex = 0;
            foreach (var record in source.Where(record => record.Type == 0x00e0)) {
                string key = Convert.ToBase64String(record.Payload);
                if (!extended.Contains(nativeIndex) && !known.ContainsKey(key)) known.Add(key, nativeIndex);
                nativeIndex = checked((ushort)(nativeIndex + 1));
            }
            var added = new List<byte[]>(); var indexes = new Dictionary<uint, ushort>();
            var extensions = new List<byte[]>();
            foreach (var item in generated._styleIndexMap) {
                byte[] payload = appended[item.Value - required]; string key = Convert.ToBase64String(payload);
                generated.ExtendedProperties.TryGetValue(item.Key, out byte[]? properties);
                if (properties != null) key += "|" + Convert.ToBase64String(properties);
                if (!known.TryGetValue(key, out ushort index)) {
                    index = checked((ushort)(nativeCount + added.Count)); known.Add(key, index); added.Add(payload);
                    if (properties != null) extensions.Add(LegacyXlsStyleExtensions.BuildExtension(index, properties));
                }
                indexes.Add(item.Key, index);
            }
            return new LegacyXlsStyleTable(indexes, formats, added, Array.Empty<byte[]>()) { CellFormatExtensionRecords = extensions };
        }

    }
}
