using System.Globalization;
using System.Text;

namespace OfficeIMO.Archives.Benchmarks.Codecs;

/// <summary>A named byte payload for the single-stream codec lanes.</summary>
internal sealed record CodecInput(string Kind, string Size, byte[] Data) {
    internal string Name => Kind + "/" + Size;
}

/// <summary>A named set of files for the container lanes.</summary>
internal sealed record ContainerInput(string Kind, string Size, IReadOnlyList<(string Path, byte[] Data)> Files) {
    internal string Name => Kind + "/" + Size;
    internal long TotalBytes => Files.Sum(static file => (long)file.Data.Length);
}

/// <summary>
/// Deterministic generated inputs: prose, JSON, CSV, spreadsheet XML, incompressible bytes standing in for media that
/// is already compressed, and one large mixed file. Every byte comes from a fixed-seed generator, so each run and each
/// machine compresses the same data.
/// </summary>
internal static class CodecCorpus {
    internal const int SmallBytes = 64 * 1024;
    internal const int MediumBytes = 4 * 1024 * 1024;
    internal const int LargeBytes = 100 * 1024 * 1024;

    private static readonly string[] Words = (
        "account amount approved archive balance batch branch budget cache change client column commit company " +
        "contract cost customer data date delivery department document entry error event field file filter " +
        "forecast group header history index invoice item journal ledger line list manager margin member month " +
        "network number order owner page partner payment period plan price process product project quarter " +
        "record region report request result review revenue row sales schedule section service sheet status " +
        "stock summary supplier table target task team total transaction update user value vendor version " +
        "warehouse week the of and to in for with on by from is was are this that per each").Split(' ');

    internal static IReadOnlyList<CodecInput> StreamInputs(bool includeLarge) {
        var inputs = new List<CodecInput>();
        foreach ((string size, int bytes) in new[] { ("64KiB", SmallBytes), ("4MiB", MediumBytes) }) {
            inputs.Add(new("text", size, Text(bytes, 1)));
            inputs.Add(new("json", size, Json(bytes, 2)));
            inputs.Add(new("csv", size, Csv(bytes, 3)));
            inputs.Add(new("sheet-xml", size, SheetXml(bytes, 4)));
            inputs.Add(new("media", size, Random(bytes, 5)));
        }
        if (includeLarge) inputs.Add(new("mixed", "100MiB", Mixed(LargeBytes, 6)));
        return inputs;
    }

    internal static IReadOnlyList<ContainerInput> ContainerInputs(bool includeLarge) {
        var inputs = new List<ContainerInput> {
            new("documents", "small", Documents(12, 16 * 1024, 10)),
            new("documents", "medium", Documents(96, 64 * 1024, 11)),
            new("office-package", "medium", OfficePackage(8, 12)),
            new("source-tree", "medium", SourceTree(1500, 13)),
            new("media", "medium", Media(6, 1024 * 1024, 14))
        };
        if (includeLarge) {
            inputs.Add(new("source-tree", "large", SourceTree(12_000, 15)));
            inputs.Add(new("mixed", "large", new[] { ("data/mixed.bin", Mixed(LargeBytes, 16)) }));
        }
        return inputs;
    }

    internal static byte[] Text(int length, int seed) {
        var random = new Lcg(seed);
        var builder = new StringBuilder(length + 256);
        while (builder.Length < length) {
            int words = 6 + random.Next(14);
            for (int word = 0; word < words; word++) {
                string value = Words[random.Next(Words.Length)];
                if (word == 0) builder.Append(char.ToUpperInvariant(value[0])).Append(value, 1, value.Length - 1);
                else builder.Append(' ').Append(value);
                if (random.Next(9) == 0) builder.Append(' ').Append(random.Next(100_000).ToString(CultureInfo.InvariantCulture));
            }
            builder.Append(random.Next(6) == 0 ? ".\n\n" : ". ");
        }
        return Fit(builder, length);
    }

    internal static byte[] Json(int length, int seed) {
        var random = new Lcg(seed);
        var builder = new StringBuilder(length + 512).Append("[\n");
        for (int id = 1; builder.Length < length; id++) {
            builder.Append("  {\"id\":").Append(id)
                .Append(",\"account\":\"ACC-").Append(random.Next(10_000).ToString("D5", CultureInfo.InvariantCulture))
                .Append("\",\"owner\":\"").Append(Words[random.Next(Words.Length)]).Append(' ').Append(Words[random.Next(Words.Length)])
                .Append("\",\"amount\":").Append((random.Next(10_000_000) / 100D).ToString("0.00", CultureInfo.InvariantCulture))
                .Append(",\"currency\":\"").Append(random.Next(3) switch { 0 => "EUR", 1 => "USD", _ => "PLN" })
                .Append("\",\"approved\":").Append(random.Next(4) == 0 ? "false" : "true")
                .Append(",\"date\":\"2026-").Append((1 + random.Next(12)).ToString("D2", CultureInfo.InvariantCulture)).Append('-')
                .Append((1 + random.Next(28)).ToString("D2", CultureInfo.InvariantCulture))
                .Append("\",\"tags\":[\"").Append(Words[random.Next(Words.Length)]).Append("\",\"").Append(Words[random.Next(Words.Length)])
                .Append("\"]},\n");
        }
        return Fit(builder, length);
    }

    internal static byte[] Csv(int length, int seed) {
        var random = new Lcg(seed);
        var builder = new StringBuilder(length + 256).Append("Id,Account,Owner,Region,Amount,Quantity,Status,Date\n");
        for (int id = 1; builder.Length < length; id++) {
            builder.Append(id).Append(",ACC-").Append(random.Next(10_000).ToString("D5", CultureInfo.InvariantCulture))
                .Append(',').Append(Words[random.Next(Words.Length)]).Append(',').Append(Words[random.Next(24)])
                .Append(',').Append((random.Next(10_000_000) / 100D).ToString("0.00", CultureInfo.InvariantCulture))
                .Append(',').Append(random.Next(500))
                .Append(',').Append(random.Next(4) == 0 ? "Review" : "Approved")
                .Append(",2026-").Append((1 + random.Next(12)).ToString("D2", CultureInfo.InvariantCulture)).Append('-')
                .Append((1 + random.Next(28)).ToString("D2", CultureInfo.InvariantCulture)).Append('\n');
        }
        return Fit(builder, length);
    }

    internal static byte[] SheetXml(int length, int seed) {
        var random = new Lcg(seed);
        var builder = new StringBuilder(length + 512)
            .Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n")
            .Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");
        for (int row = 1; builder.Length < length; row++) {
            builder.Append("<row r=\"").Append(row).Append("\">");
            for (int column = 0; column < 8; column++) {
                string reference = ((char)('A' + column)).ToString() + row.ToString(CultureInfo.InvariantCulture);
                if (column % 3 == 1) builder.Append("<c r=\"").Append(reference).Append("\" t=\"s\"><v>").Append(random.Next(400)).Append("</v></c>");
                else builder.Append("<c r=\"").Append(reference).Append("\" s=\"").Append(1 + column % 4).Append("\"><v>")
                    .Append((random.Next(10_000_000) / 100D).ToString("0.##", CultureInfo.InvariantCulture)).Append("</v></c>");
            }
            builder.Append("</row>");
        }
        return Fit(builder, length);
    }

    internal static byte[] Random(int length, int seed) {
        var random = new Lcg(seed);
        var data = new byte[length];
        for (int index = 0; index < data.Length; index += 4) {
            uint value = random.NextUInt();
            for (int offset = 0; offset < 4 && index + offset < data.Length; offset++) data[index + offset] = (byte)(value >> (offset * 8));
        }
        return data;
    }

    // One-MiB chunks cycling through every kind, with one chunk in five incompressible.
    internal static byte[] Mixed(int length, int seed) {
        const int chunk = 1024 * 1024;
        var data = new byte[length];
        for (int offset = 0, index = 0; offset < length; offset += chunk, index++) {
            int count = Math.Min(chunk, length - offset);
            byte[] part = (index % 5) switch {
                0 => Text(count, seed + index),
                1 => Json(count, seed + index),
                2 => Csv(count, seed + index),
                3 => SheetXml(count, seed + index),
                _ => Random(count, seed + index)
            };
            Buffer.BlockCopy(part, 0, data, offset, count);
        }
        return data;
    }

    private static IReadOnlyList<(string, byte[])> Documents(int count, int bytes, int seed) {
        var files = new List<(string, byte[])>(count);
        for (int index = 0; index < count; index++) {
            int size = bytes / 2 + (index * 7919 % bytes);
            files.Add((index % 3) switch {
                0 => ($"docs/notes-{index:D3}.txt", Text(size, seed * 1000 + index)),
                1 => ($"data/records-{index:D3}.json", Json(size, seed * 1000 + index)),
                _ => ($"data/table-{index:D3}.csv", Csv(size, seed * 1000 + index))
            });
        }
        return files;
    }

    // The parts of a spreadsheet package: content types, relationships, shared strings, styles and worksheets.
    private static IReadOnlyList<(string, byte[])> OfficePackage(int sheets, int seed) {
        var files = new List<(string, byte[])> {
            ("[Content_Types].xml", Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>")),
            ("_rels/.rels", Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>")),
            ("xl/workbook.xml", SheetXml(2 * 1024, seed)),
            ("xl/styles.xml", SheetXml(24 * 1024, seed + 1)),
            ("xl/sharedStrings.xml", Text(256 * 1024, seed + 2))
        };
        for (int sheet = 1; sheet <= sheets; sheet++) files.Add(($"xl/worksheets/sheet{sheet}.xml", SheetXml(512 * 1024 + sheet * 4096, seed + 10 + sheet)));
        return files;
    }

    private static IReadOnlyList<(string, byte[])> SourceTree(int count, int seed) {
        var random = new Lcg(seed);
        var files = new List<(string, byte[])>(count);
        for (int index = 0; index < count; index++) {
            string folder = $"src/{Words[index % 40]}/{Words[(index / 40) % 60]}";
            var builder = new StringBuilder("namespace Sample.").Append(Words[index % 40]).Append(";\n\ninternal sealed class Type").Append(index).Append(" {\n");
            int members = 4 + random.Next(40);
            for (int member = 0; member < members; member++) {
                string name = Words[random.Next(Words.Length)];
                builder.Append("    internal int ").Append(char.ToUpperInvariant(name[0])).Append(name, 1, name.Length - 1).Append(member)
                    .Append("(int value) {\n        if (value < ").Append(random.Next(1000)).Append(") return value * ").Append(random.Next(97))
                    .Append(";\n        return value + ").Append(random.Next(1000)).Append(";\n    }\n\n");
            }
            files.Add(($"{folder}/Type{index:D5}.cs", Encoding.UTF8.GetBytes(builder.Append("}\n").ToString())));
        }
        return files;
    }

    private static IReadOnlyList<(string, byte[])> Media(int count, int bytes, int seed) {
        var files = new List<(string, byte[])>(count);
        for (int index = 0; index < count; index++) files.Add(($"media/clip-{index:D2}.bin", Random(bytes, seed * 100 + index)));
        return files;
    }

    private static byte[] Fit(StringBuilder builder, int length) {
        byte[] bytes = Encoding.UTF8.GetBytes(builder.ToString());
        return bytes.Length == length ? bytes : bytes.AsSpan(0, length).ToArray();
    }

    private sealed class Lcg(int seed) {
        private ulong _state = unchecked((ulong)seed * 0x9E3779B97F4A7C15UL + 0x632BE59BD9B4E019UL);

        internal uint NextUInt() {
            _state = unchecked(_state * 6364136223846793005UL + 1442695040888963407UL);
            return (uint)(_state >> 32);
        }

        internal int Next(int bound) => (int)((ulong)NextUInt() * (uint)bound >> 32);
    }
}
