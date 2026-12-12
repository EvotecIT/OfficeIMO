using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static class AccessNativeReportSettings {
        internal static AccessReportPageSettings Read(AccessDesignerNode report, (int Width, int Height)? sheet = null) {
            // PrtMip stores left, top, right and bottom as consecutive signed twip values.
            byte[] data = PrintRecord(report).Payload.GetBytes();
            int left = I32(data, 0), top = I32(data, 4), right = I32(data, 8), bottom = I32(data, 12);
            if (left < 0 || top < 0 || right < 0 || bottom < 0)
                throw new InvalidDataException("A saved report margin is negative.");
            var (width, height) = sheet ?? Paper(report);
            if (!sheet.HasValue && ((long)left + right >= width || (long)top + bottom >= height))
                throw new InvalidDataException("Saved report margins leave no printable area.");
            if ((long)left + right >= width) throw new ArgumentOutOfRangeException(nameof(width));
            if ((long)top + bottom >= height) throw new ArgumentOutOfRangeException(nameof(height));
            return new AccessReportPageSettings(width, height, left, top, right, bottom,
                sheet.HasValue ? null : Columns(data));
        }

        // PrtMip uses signed Long fields. The explicit-sheet overload retains
        // its margin-only contract even when the file has an unsupported grid.
        private static AccessReportColumns? Columns(byte[] data) {
            int defaults = I32(data, 28), count = I32(data, 32);
            int horizontal = I32(data, 36), vertical = I32(data, 40);
            if (count < 1 || horizontal < 0 || vertical < 0)
                throw new InvalidDataException("Invalid report column count or spacing.");
            if (defaults is not (0 or 1 or -1) || I32(data, 16) != 0)
                throw new NotSupportedException("Unsupported report sizing or data-only mode.");
            if (count == 1 && defaults != 0 && vertical == 0) return null;
            var order = I32(data, 44) switch {
                1953 => AccessReportColumnOrder.AcrossThenDown,
                1954 => AccessReportColumnOrder.DownThenAcross,
                _ => throw new NotSupportedException("Unknown report column order.")
            };
            if (defaults != 0) return new AccessReportColumns(count, order, horizontal, vertical);
            int width = I32(data, 20), height = I32(data, 24);
            if (width <= 0 || height <= 0)
                throw new InvalidDataException("The saved report item dimensions must be positive.");
            return new AccessReportColumns(count, order, horizontal, vertical, width, height);
        }

        private static AccessDesignerProperty PrintRecord(AccessDesignerNode report) {
            var record = Property(report, 234, 189);
            if (record == null || record.Payload.Length != 56)
                throw new NotSupportedException("Expected one 56-byte PrtMip report property.");
            return record;
        }

        internal static bool HasGrid(AccessDesignerNode report) => Columns(PrintRecord(report).Payload.GetBytes()) != null;

        internal static void Write(byte[] blob, AccessDesignerNode report, AccessReportPageSettings settings) {
            var record = PrintRecord(report);
            var columns = settings.Columns;
            var data = record.Payload.GetBytes();
            using var writer = new BinaryWriter(new MemoryStream(blob));
            writer.BaseStream.Position = record.PayloadOffset;
            writer.Write(settings.LeftMargin);
            writer.Write(settings.TopMargin);
            writer.Write(settings.RightMargin);
            writer.Write(settings.BottomMargin);
            // Preserve DataOnly, reserved fields, unused item sizes and the
            // producer's original nonzero representation of DefaultSize.
            if (columns == null && Columns(data) == null) return;
            if (columns?.ItemWidth is int width) {
                writer.BaseStream.Position = record.PayloadOffset + 20;
                writer.Write(width);
                writer.Write(columns.ItemHeight!.Value);
            }
            writer.BaseStream.Position = record.PayloadOffset + 28;
            int defaults = I32(data, 28);
            writer.Write(columns?.ItemWidth != null ? 0 : defaults == 0 ? 1 : defaults);
            writer.Write(columns?.Count ?? 1);
            writer.Write(columns?.ColumnSpacing ?? I32(data, 36));
            writer.Write(columns?.RowSpacing ?? 0);
            writer.Write(columns?.Order == AccessReportColumnOrder.DownThenAcross ? 1954 : 1953);
        }

        private static AccessDesignerProperty? Property(AccessDesignerNode report, uint id, ushort code) {
            var matches = report.Properties.Where(p => p.NativeId == id || p.NativeCode == code).Take(2).ToArray();
            if (matches.Length == 0) return null;
            var record = matches[0];
            if (matches.Length != 1 || record.NativeId != id || record.NativeCode != code ||
                record.NativeType != 11 || record.NativeDefaultWidth != 0)
                throw new NotSupportedException("Ambiguous or unsupported native report print property.");
            return record;
        }

        private static (int Width, int Height) Paper(AccessDesignerNode report) {
            var ansi = Property(report, 235, 190);
            var unicode = Property(report, 419, 679);
            if (ansi == null && unicode == null)
                throw new NotSupportedException("No saved printer mode. Supply the oriented paper width and height in twips.");
            var first = ansi != null ? Decode(ansi, false) : Decode(unicode!, true);
            if (ansi != null && unicode != null && first != Decode(unicode, true))
                throw new InvalidDataException("The saved ANSI and Unicode printer modes disagree on paper geometry.");
            return first.Landscape ? (first.Height, first.Width) : (first.Width, first.Height);
        }

        // DEVMODEA/W from wingdi.h. Skip the device name and never interpret or load
        // driver-private data. Only fields explicitly selected by dmFields are valid.
        private static (int Width, int Height, bool Landscape) Decode(AccessDesignerProperty record, bool unicode) {
            int offset = unicode ? 64 : 32;
            int size = unicode ? 220 : 156;
            if (record.Payload.Length < size || record.Payload.Length > size + ushort.MaxValue)
                throw new InvalidDataException("Invalid saved printer mode length.");
            byte[] bytes = record.Payload.GetBytes();
            if (U16(bytes, offset + 4) != size)
                throw new NotSupportedException("Unsupported DEVMODE header size.");
            if (size + U16(bytes, offset + 6) != bytes.Length)
                throw new InvalidDataException("Invalid saved printer mode extension length.");

            const uint orientation = 1, paperSize = 2, paperLength = 4, paperWidth = 8;
            uint fields = U32(bytes, offset + 8);
            int direction = I16(bytes, offset + 12);
            if ((fields & orientation) == 0 || direction is not (1 or 2))
                throw new NotSupportedException("The saved printer mode has no qualified paper orientation.");
            int paper = (fields & paperSize) == 0 ? 0 : I16(bytes, offset + 14);
            uint dimensions = fields & (paperWidth | paperLength);
            if (dimensions != 0) {
                if (dimensions != (paperWidth | paperLength))
                    throw new NotSupportedException("The saved printer mode specifies only one paper dimension.");
                int length = I16(bytes, offset + 16), width = I16(bytes, offset + 18);
                if (width <= 0 || length <= 0)
                    throw new InvalidDataException("Saved paper dimensions must be positive.");
                // DEVMODE uses tenths of a millimeter. Round each custom edge once.
                return (Twips(width), Twips(length), direction == 2);
            }
            // Windows DMPAPER codes. Use nominal sheet edges unless a desktop
            // export has established the Access-specific geometry for that code.
            var sheet = paper switch {
                1 or 2 => (12240, 15840), // Letter, Letter Small
                3 or 17 => (15840, 24480), // Tabloid, 11 x 17
                4 => (24480, 15840), // Ledger
                5 => (12240, 20160), // Legal
                6 => (7920, 12240), // Statement
                7 => (10440, 15120), // Executive
                8 => (Twips(2970), Twips(4200)), // A3
                9 => (11908, 16840), // A4 measured in Access PDF output
                10 => (Twips(2100), Twips(2970)), // A4 Small
                11 => (Twips(1480), Twips(2100)), // A5
                14 => (12240, 18720), // Folio
                15 => (Twips(2150), Twips(2750)), // Quarto
                16 => (14400, 20160), // 10 x 14
                66 => (Twips(4200), Twips(5940)), // A2
                70 => (Twips(1050), Twips(1480)), // A6
                _ => throw new NotSupportedException("Supply oriented paper dimensions for this saved paper size.")
            };
            return (sheet.Item1, sheet.Item2, direction == 2);
        }

        private static int Twips(int tenths) => (tenths * 1440 + 127) / 254;
    }
}
