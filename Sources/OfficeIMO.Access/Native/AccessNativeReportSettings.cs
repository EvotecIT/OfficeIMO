using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static class AccessNativeReportSettings {
        // Access 16 single-column PrtMip. DefaultSize leaves the stored item dimensions unused.
        internal static byte[] SingleColumnMargins((int Left, int Top, int Right, int Bottom) margins) {
            using var stream = new MemoryStream(56);
            using var writer = new BinaryWriter(stream);
            foreach (int value in new[] { margins.Left, margins.Top, margins.Right, margins.Bottom,
                0, 7200, 4320, 1, 1, 360, 0, 1953, 1, 1 })
                writer.Write(value);
            return stream.ToArray();
        }

        internal static void RestoreMargins(AccessDesignerNode report, AccessDesign layout) {
            byte[] data = PrintRecord(report).Payload.GetBytes();
            var margins = (Left: I32(data, 0), Top: I32(data, 4), Right: I32(data, 8), Bottom: I32(data, 12));
            if (!data.SequenceEqual(SingleColumnMargins(margins)))
                throw new NotSupportedException("Structural editing requires the single-column report margin layout.");
            layout.PageMargins(margins.Left, margins.Top, margins.Right, margins.Bottom);
        }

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
            writer.Write(settings.LeftMarginTwips);
            writer.Write(settings.TopMarginTwips);
            writer.Write(settings.RightMarginTwips);
            writer.Write(settings.BottomMarginTwips);
            // Preserve DataOnly, reserved fields, unused item sizes and the
            // producer's original nonzero representation of DefaultSize.
            if (columns == null && Columns(data) == null) return;
            if (columns?.ItemWidthTwips is int width) {
                writer.BaseStream.Position = record.PayloadOffset + 20;
                writer.Write(width);
                writer.Write(columns.ItemHeightTwips!.Value);
            }
            writer.BaseStream.Position = record.PayloadOffset + 28;
            int defaults = I32(data, 28);
            writer.Write(columns?.ItemWidthTwips != null ? 0 : defaults == 0 ? 1 : defaults);
            writer.Write(columns?.Count ?? 1);
            writer.Write(columns?.ColumnSpacingTwips ?? I32(data, 36));
            writer.Write(columns?.RowSpacingTwips ?? 0);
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

        internal static byte[] SetOrientation(byte[] blob, byte[]? delta, AccessDesignerNode report, OfficePageOrientation orientation) {
            var paper = Read(report);
            if (paper.WidthTwips == paper.HeightTwips)
                throw new NotSupportedException("A square sheet has no distinct portrait and landscape geometry.");
            bool swap = (paper.WidthTwips > paper.HeightTwips) != (orientation == OfficePageOrientation.Landscape);
            return EditModes(blob, delta, report, (stream, offset, _) => {
                if (swap) stream[offset] = (byte)(3 - stream[offset]);
            });
        }

        internal static byte[] SetPaperSize(byte[] blob, byte[]? delta, AccessDesignerNode report, AccessPaperSize size) {
            Read(report);
            return EditModes(blob, delta, report, (stream, offset, unicode) => {
                // Offsets relative to dmOrientation in DEVMODEA and DEVMODEW.
                const uint paperFields = 2 | 4 | 8, formName = 0x10000;
                uint flags = U32(stream, offset - 4);
                int previous = I16(stream, offset + 2);
                if ((flags & paperFields) != 2 || !Enum.IsDefined(typeof(AccessPaperSize), previous))
                    throw new NotSupportedException("Change a supported standard sheet without explicit printer dimensions.");
                if ((flags & formName) != 0) {
                    var encoding = unicode ? System.Text.Encoding.Unicode : System.Text.Encoding.ASCII;
                    var name = stream.AsSpan(offset + 26, unicode ? 64 : 32);
                    var expected = encoding.GetBytes(((AccessPaperSize)previous).ToString() + "\0");
                    if (!name.StartsWith(expected))
                        throw new NotSupportedException("The saved printer form name does not match the standard paper code.");
                    if (previous != (int)size) {
                        // Preserve opaque bytes beyond the two terminated names.
                        name.Slice(0, expected.Length).Clear();
                        encoding.GetBytes(size.ToString() + "\0").AsSpan().CopyTo(name);
                    }
                }
                // Both the old and new standard codes fit in the low byte.
                stream[offset + 2] = checked((byte)size);
            });
        }

        private static byte[] EditModes(byte[] blob, byte[]? delta, AccessDesignerNode report, Action<byte[], int, bool> edit) {
            var ansi = Property(report, 235, 190);
            var unicode = Property(report, 419, 679);
            bool compactBound = report is { ExtendedCompact: true, IncludesDelta: false, RecordSource: not null };
            if (ansi == null || (compactBound ? unicode != null : unicode == null))
                throw new NotSupportedException("Expected one ANSI mode on a bound compact report or paired modes on a supported desktop report.");

            // Merged properties retain offsets relative to their original streams.
            var result = (byte[])blob.Clone();
            Apply(result, ansi, false);
            if (unicode != null) Apply(delta ?? result, unicode, true);
            return result;

            void Apply(byte[] stream, AccessDesignerProperty mode, bool wide) {
                var payload = mode.Payload.GetBytes();
                if (mode.PayloadOffset < 0 || mode.PayloadOffset > stream.Length - payload.Length ||
                    !stream.AsSpan(mode.PayloadOffset, payload.Length).SequenceEqual(payload))
                    throw new NotSupportedException("The saved printer mode is outside the expected report stream.");
                edit(stream, mode.PayloadOffset + (wide ? 76 : 44), wide);
            }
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
            var sheet = StandardPaper(paper);
            return (sheet.Width, sheet.Height, direction == 2);
        }

        // DMPAPER codes from wingdi.h. Rotated codes already exchange the
        // physical edges. dmOrientation applies independently to those edges.
        private static (int Width, int Height) StandardPaper(int paper) {
            static (int, int) Metric(int width, int height) => (Twips(width * 10), Twips(height * 10));
            // Use the built-in Windows form dimensions, including where the
            // nominal dimensions in older SDK comments differ. Printer access
            // is never required to read a saved report.
            int original = paper switch {
                >= 84 and <= 87 or >= 106 and <= 118 => paper - 13,
                92 => 91,
                _ => paper
            };
            var sheet = original switch {
                1 or 2 or 18 or 54 => (12240, 15840), // Letter, Letter Small, Note, Letter Transverse
                3 or 17 => (15840, 24480), // Tabloid, 11 x 17
                4 => (24480, 15840), // Ledger
                5 => (12240, 20160), // Legal
                6 => (7920, 12240), // Statement
                7 => (10440, 15120), // Executive
                8 or 67 => Metric(297, 420), // A3 and A3 Transverse
                9 => (11908, 16840), // A4 measured in Access PDF output
                10 or 55 => Metric(210, 297), // A4 Small and A4 Transverse
                11 or 61 => Metric(148, 210), // A5 and A5 Transverse
                12 => Metric(257, 364), // JIS B4, paired with B4 Rotated (79)
                13 or 62 => Metric(182, 257), // JIS B5 and B5 Transverse
                14 or 41 => (12240, 18720), // Folio and German Legal Fanfold
                15 => Metric(215, 275), // Quarto
                16 => (14400, 20160), // 10 x 14
                19 => (5580, 12780), // US envelopes #9 through #14
                20 => (5940, 13680),
                21 => (6480, 14940),
                22 => (6840, 15840),
                23 => (7200, 16560),
                24 => (24480, 31680), // C sheet
                25 => (31680, 48960), // D sheet
                26 => (48960, 63360), // E sheet
                27 => Metric(110, 220), // DL
                28 => Metric(162, 229), // C5
                29 => Metric(324, 458), // C3
                30 => Metric(229, 324), // C4
                31 => Metric(114, 162), // C6
                32 => Metric(114, 229), // C65
                33 or 42 => Metric(250, 353), // B4 envelope and ISO B4
                34 => Metric(176, 250), // B5 envelope
                35 => Metric(176, 125), // B6 envelope
                36 => Metric(110, 230), // Italy envelope
                37 => (5580, 10800), // Monarch
                38 => (5220, 9360), // Personal
                39 => (21420, 15840), // US fanfold
                40 => (12240, 17280), // German standard fanfold
                43 => Metric(100, 148), // Japanese postcard
                44 => (12960, 15840), // 9 x 11
                45 => (14400, 15840), // 10 x 11
                46 => (21600, 15840), // 15 x 11
                47 => Metric(220, 220), // Invitation
                50 or 56 => (13680, 17280), // Letter Extra and Letter Extra Transverse
                51 => (13680, 21600), // Legal Extra
                52 => (17280, 25920), // Tabloid Extra
                53 => (13349, 18274), // A4 Extra, 9.27 x 12.69 inches
                57 => Metric(227, 356), // Super A
                58 => Metric(305, 487), // Super B
                59 => (12240, 18274), // Letter Plus
                60 => Metric(210, 330), // A4 Plus
                63 or 68 => Metric(322, 445), // A3 Extra and A3 Extra Transverse
                64 => Metric(174, 235), // A5 Extra
                65 => Metric(201, 276), // ISO B5 Extra
                66 => Metric(420, 594), // A2
                69 => Metric(200, 148), // Double Japanese postcard
                70 => Metric(105, 148), // A6
                71 => Metric(240, 332), // Japanese Kaku #2
                72 => Metric(216, 277), // Kaku #3
                73 => Metric(120, 235), // Chou #3
                74 => Metric(90, 205), // Chou #4
                75 => (15840, 12240), // Letter Rotated
                76 => Metric(420, 297), // A3 Rotated
                77 => Metric(297, 210), // A4 Rotated
                78 => Metric(210, 148), // A5 Rotated
                79 => Metric(364, 257), // JIS B4 Rotated
                80 => Metric(257, 182), // JIS B5 Rotated
                81 => Metric(148, 100), // Japanese postcard Rotated
                82 => Metric(148, 200), // Double Japanese postcard Rotated
                83 => Metric(148, 105), // A6 Rotated
                88 => Metric(128, 182), // JIS B6
                89 => Metric(182, 128), // JIS B6 Rotated
                90 => (17280, 15840), // 12 x 11
                91 => Metric(105, 235), // Japanese You #4
                93 => Metric(188, 260), // PRC 16K
                94 => Metric(130, 184), // PRC 32K
                95 => Metric(140, 203), // PRC 32K Big
                96 => Metric(102, 165), // PRC envelopes #1 through #10
                97 => Metric(102, 176),
                98 => Metric(125, 176),
                99 => Metric(110, 208),
                100 => Metric(110, 220),
                101 => Metric(120, 230),
                102 => Metric(160, 230),
                103 => Metric(120, 309),
                104 => Metric(229, 324),
                105 => Metric(324, 458),
                _ => throw new NotSupportedException("Supply oriented paper dimensions for this saved paper size.")
            };
            return paper == original ? sheet : (sheet.Item2, sheet.Item1);
        }

        private static int Twips(int tenths) => (tenths * 1440 + 127) / 254;
    }
}
