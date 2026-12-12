using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    // MPP14 local formulas live before seven relative section boundaries. Retain
    // all subsequent sections verbatim, including graphical indicator rules.
    private void WriteFormulas(ProjectNativePropertySet properties) {
        const uint property = 0x02401390;
        if (!_properties.TryGetValue(property, out var fields) || fields.Length < 8) return;
        var edits = new Dictionary<uint, (string Path, string Formula)>();
        for (int i = 0; i < _document.CustomFields.Count; i++) {
            var definition = _document.CustomFields[i];
            string path = "/Definition[" + i + "]";
            if (!Changed(path + "/Formula") || Changed(path + "/FieldId") ||
                definition.Formula is not string formula || string.IsNullOrWhiteSpace(formula) ||
                formula.Length > 65536 || formula.Any(char.IsControl) ||
                !uint.TryParse(definition.FieldId, NumberStyles.None, CultureInfo.InvariantCulture, out uint id)) continue;
            edits.Add(id, (path + "/Formula", formula));
        }
        if (edits.Count == 0) return;
        int count = fields.Int32(4);
        if (count < 1 || count > (fields.Length - 8) / 8 || fields.Int32(12) != 8 + count * 8) return;
        using var buffer = new OfficeBoundedMemoryStream(_options.MaxOutputBytes);
        var directory = fields.Slice(0, 8 + count * 8).Copy();
        buffer.Write(directory, 0, directory.Length);
        for (int i = 0; i < count; i++) {
            _token.ThrowIfCancellationRequested();
            uint id = fields.UInt32(8 + i * 8);
            int start = fields.Int32(12 + i * 8);
            int end = i == count - 1 ? fields.Length : fields.Int32(20 + i * 8);
            var row = fields.Slice(start, end - start);
            Put(directory, 12 + i * 8, checked((int)buffer.Position));
            if (edits.TryGetValue(id, out var edit) && row.Length >= 36 && row.UInt32() == 0x9d) {
                int limit = row.Int32(8), position = 36;
                while (position + 2 <= limit && row.UInt16(position) != 0) position += 2;
                if (position + 2 > limit) throw new InvalidDataException("Unterminated native formula.");
                var text = Text(edit.Formula);
                int delta = text.Length - (position + 2 - 36);
                var header = row.Slice(0, 36).Copy();
                for (int offset = 8; offset < 36; offset += 4) {
                    int boundary = row.Int32(offset);
                    if (boundary < limit || boundary > row.Length)
                        throw new InvalidDataException("Invalid section offset in native formula.");
                    Put(header, offset, checked(boundary + delta));
                }
                buffer.Write(header, 0, header.Length);
                buffer.Write(text, 0, text.Length);
                var tail = row.Slice(position + 2, row.Length - position - 2).Copy();
                buffer.Write(tail, 0, tail.Length);
                Handle(edit.Path);
                Loss("PROJECT_NATIVE_FORMULA_CACHE", "Formula text changed. Stored results and indicator caches require recalculation in Project.", edit.Path);
            } else {
                var bytes = row.Copy();
                buffer.Write(bytes, 0, bytes.Length);
            }
        }
        var result = buffer.ToArray();
        Put(directory, 0, result.Length);
        directory.CopyTo(result, 0);
        properties.Set(property, 0, result);
    }
}
