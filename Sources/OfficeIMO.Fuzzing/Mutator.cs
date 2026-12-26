using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Fuzzing;

/// <summary>Byte-level mutations plus a ZIP-aware mutation that edits one package part and repacks it.</summary>
internal sealed class Mutator {
    private static readonly byte[] Interesting8 = [0, 1, 0x7F, 0x80, 0xFF, 0x10, 0x20, 0x40, 0x64];
    private static readonly int[] Interesting32 = [0, 1, -1, 0x7FFF, 0x8000, 0xFFFF, 0x10000, 0x7FFFFFFF, unchecked((int)0x80000000), 0x40000000, 1024, 4096];

    private static readonly string[] InterestingNumbers = ["0", "-1", "1", "255", "65535", "65536", "1048576", "2147483647", "2147483648", "4294967295",
        "-2147483648", "9223372036854775807", "99999999999999999999", "0.0000001", "1e308", "NaN"];

    private readonly Random _random;
    private readonly int _maxLength;
    private readonly List<byte[]> _dictionary;

    public Mutator(Random random, int maxLength, List<byte[]> dictionary) {
        _random = random;
        _maxLength = maxLength;
        _dictionary = dictionary;
    }

    public byte[] Mutate(byte[] input, IReadOnlyList<byte[]> corpus) {
        if (input.Length > 30 && input[0] == (byte)'P' && input[1] == (byte)'K' && input[2] == 3 && input[3] == 4
            && _random.Next(3) != 0) {
            byte[]? repacked = MutateZipPart(input, corpus);
            if (repacked is not null) return repacked;
        }

        var data = new List<byte>(input);
        int stack = 1 << _random.Next(1, 5);
        for (int i = 0; i < stack; i++) MutateOnce(data, corpus);
        if (data.Count > _maxLength) data.RemoveRange(_maxLength, data.Count - _maxLength);
        return data.ToArray();
    }

    private void MutateOnce(List<byte> data, IReadOnlyList<byte[]> corpus) {
        int choice = _random.Next(16);
        if (data.Count == 0 && choice < 9) choice = 9;
        switch (choice) {
            case 0: { int at = _random.Next(data.Count); data[at] ^= (byte)(1 << _random.Next(8)); break; }
            case 1: { data[_random.Next(data.Count)] = (byte)_random.Next(256); break; }
            case 2: { data[_random.Next(data.Count)] = Interesting8[_random.Next(Interesting8.Length)]; break; }
            case 3: { int at = _random.Next(data.Count); data[at] = (byte)(data[at] + _random.Next(-35, 36)); break; }
            case 4: {
                if (data.Count < 2) break;
                int at = _random.Next(data.Count - 1);
                ushort value = (ushort)(Interesting32[_random.Next(Interesting32.Length)] & 0xFFFF);
                bool big = _random.Next(2) == 0;
                data[at] = (byte)(big ? value >> 8 : value);
                data[at + 1] = (byte)(big ? value : value >> 8);
                break;
            }
            case 5: {
                if (data.Count < 4) break;
                int at = _random.Next(data.Count - 3);
                int value = Interesting32[_random.Next(Interesting32.Length)];
                if (_random.Next(2) == 0) value = (int)((data[at] | data[at + 1] << 8 | data[at + 2] << 16 | data[at + 3] << 24) + _random.Next(-64, 65));
                bool big = _random.Next(2) == 0;
                for (int b = 0; b < 4; b++) data[at + b] = (byte)(value >> (8 * (big ? 3 - b : b)));
                break;
            }
            case 6: { // delete a block
                int length = Math.Min(data.Count, 1 + _random.Next(Math.Max(1, Math.Min(data.Count, 128))));
                data.RemoveRange(_random.Next(data.Count - length + 1), length);
                break;
            }
            case 7: { // duplicate a block
                int length = 1 + _random.Next(Math.Min(data.Count, 256));
                int from = _random.Next(data.Count - length + 1);
                data.InsertRange(_random.Next(data.Count + 1), data.GetRange(from, length));
                break;
            }
            case 8: { // overwrite with a copied block
                int length = 1 + _random.Next(Math.Min(data.Count, 64));
                int from = _random.Next(data.Count - length + 1);
                int to = _random.Next(data.Count - length + 1);
                List<byte> block = data.GetRange(from, length);
                for (int b = 0; b < length; b++) data[to + b] = block[b];
                break;
            }
            case 9: { // insert random bytes
                int length = 1 + _random.Next(16);
                var bytes = new byte[length];
                _random.NextBytes(bytes);
                data.InsertRange(_random.Next(data.Count + 1), bytes);
                break;
            }
            case 10:
            case 11: { // dictionary token
                if (_dictionary.Count == 0) goto case 9;
                byte[] token = _dictionary[_random.Next(_dictionary.Count)];
                int at = _random.Next(data.Count + 1);
                if (choice == 10 || at + token.Length > data.Count) {
                    data.InsertRange(at, token);
                } else {
                    for (int b = 0; b < token.Length; b++) data[at + b] = token[b];
                }
                break;
            }
            case 12: { // splice with another corpus entry
                if (corpus.Count == 0) break;
                byte[] other = corpus[_random.Next(corpus.Count)];
                if (other.Length == 0) break;
                int cut = _random.Next(data.Count + 1);
                int from = _random.Next(other.Length);
                data.RemoveRange(cut, data.Count - cut);
                data.AddRange(other.Skip(from).Take(_maxLength));
                break;
            }
            case 13:
            case 14: { // write another number over a decimal one, such as an XML attribute or a CSS length
                if (!ReplaceNumber(data)) goto case 9;
                break;
            }
            default: { // truncate
                if (data.Count > 1) {
                    int keep = _random.Next(1, data.Count);
                    data.RemoveRange(keep, data.Count - keep);
                }
                break;
            }
        }
    }

    private bool ReplaceNumber(List<byte> data) {
        if (data.Count == 0) return false;
        int start = _random.Next(data.Count), end = Math.Min(data.Count, start + 512);
        while (start < end && !char.IsAsciiDigit((char)data[start])) start++;
        if (start == end) return false;
        int length = 1;
        while (start + length < data.Count && length < 20 && char.IsAsciiDigit((char)data[start + length])) length++;
        string number = _random.Next(4) == 0 ? _random.Next(100_000).ToString(CultureInfo.InvariantCulture)
            : InterestingNumbers[_random.Next(InterestingNumbers.Length)];
        data.RemoveRange(start, length);
        data.InsertRange(start, Encoding.ASCII.GetBytes(number));
        return true;
    }

    /// <summary>Opens the package, mutates one part's bytes and stores every part uncompressed with a correct CRC.</summary>
    private byte[]? MutateZipPart(byte[] input, IReadOnlyList<byte[]> corpus) {
        try {
            var parts = new List<(string Name, byte[] Data)>();
            // The rewritten package stores every part uncompressed and must fit in _maxLength,
            // so the parts together never need more than that: stop decompressing past it.
            long remaining = _maxLength;
            using (var zip = new ZipArchive(new MemoryStream(input), ZipArchiveMode.Read)) {
                if (zip.Entries.Count == 0 || zip.Entries.Count > 512) return null;
                foreach (ZipArchiveEntry entry in zip.Entries) {
                    if (entry.Length > remaining) return null;
                    using Stream stream = entry.Open();
                    byte[]? data = ReadBounded(stream, remaining);
                    if (data == null) return null;
                    remaining -= data.Length;
                    parts.Add((entry.FullName, data));
                }
            }
            int index = _random.Next(parts.Count);
            int action = _random.Next(10);
            if (action == 0 && parts.Count > 1) {
                parts.RemoveAt(index);
            } else if (action == 1) {
                parts.Add((parts[index].Name, parts[index].Data));
            } else if (action == 2) {
                parts[index] = (MutateName(parts[index].Name), parts[index].Data);
            } else {
                var data = new List<byte>(parts[index].Data);
                int stack = 1 << _random.Next(0, 4);
                for (int i = 0; i < stack; i++) MutateOnce(data, corpus);
                parts[index] = (parts[index].Name, data.ToArray());
            }

            var output = new MemoryStream();
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach ((string name, byte[] data) in parts) {
                    ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.NoCompression);
                    using Stream stream = entry.Open();
                    stream.Write(data, 0, data.Length);
                }
            }
            return output.Length <= _maxLength ? output.ToArray() : null;
        } catch (InvalidDataException) {
            return null;
        } catch (IOException) {
            return null;
        } catch (ArgumentException) {
            return null;
        }
    }

    private static byte[]? ReadBounded(Stream stream, long limit) {
        var buffer = new MemoryStream();
        byte[] chunk = new byte[81920];
        int read;
        while ((read = stream.Read(chunk, 0, chunk.Length)) > 0) {
            if (buffer.Length + read > limit) return null;
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }

    private string MutateName(string name) {
        string[] variants = ["../" + name, "/" + name, name + "/", name.ToUpperInvariant(), name.Replace('/', '\\'), name + "\0x", ""];
        return variants[_random.Next(variants.Length)];
    }

    /// <summary>Printable tokens from the seeds, used as a mutation dictionary.</summary>
    public static List<byte[]> BuildDictionary(IEnumerable<byte[]> seeds) {
        var counts = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (byte[] seed in seeds) {
            int start = -1;
            for (int i = 0; i <= seed.Length; i++) {
                bool word = i < seed.Length && (char.IsLetterOrDigit((char)seed[i]) || seed[i] is (byte)'/' or (byte)'<' or (byte)':' or (byte)'\\' or (byte)'_') && seed[i] < 0x80;
                if (word && start < 0) start = i;
                if (!word && start >= 0) {
                    int length = i - start;
                    if (length is >= 3 and <= 24) {
                        string token = Encoding.ASCII.GetString(seed, start, length);
                        counts[token] = counts.TryGetValue(token, out int count) ? count + 1 : 1;
                    }
                    start = -1;
                }
            }
        }
        return counts.Where(pair => pair.Value >= 2)
            .OrderByDescending(pair => pair.Value)
            .Take(512)
            .Select(pair => Encoding.ASCII.GetBytes(pair.Key))
            .ToList();
    }
}
