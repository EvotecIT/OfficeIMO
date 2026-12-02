using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

internal sealed class ThunderbirdMigrationJournal : IDisposable {
    internal const string FileName = "officeimo-mailbox-manifest.tsv";
    internal const string Version = "officeimo_thunderbird_mailbox_v1";
    internal static readonly UTF8Encoding Encoding = new UTF8Encoding(false, true);
    internal static readonly string InitialHash = new string('0', 64);
    private const int MaximumRowCharacters = 65_536;
    private readonly FileStream _stream;
    private string _hash;

    internal ThunderbirdMigrationJournal(string path, bool resume, string hash) {
        _stream = new FileStream(path, resume ? FileMode.Open : FileMode.CreateNew,
            FileAccess.Write, FileShare.Read, 64 * 1024);
        _stream.Position = _stream.Length;
        _hash = hash;
    }

    internal void Append(params string[] fields) {
        string line = string.Join("\t", fields);
        if (line.Length > MaximumRowCharacters) throw new InvalidDataException("The mailbox manifest row is too large.");
        _hash = Extend(_hash, line);
        byte[] bytes = Encoding.GetBytes(line + "\n");
        _stream.Write(bytes, 0, bytes.Length);
    }

    internal void Checkpoint(ThunderbirdMigrationCheckpoint state) {
        _stream.Flush(flushToDisk: true);
        state.JournalLength = _stream.Length;
        state.JournalHash = _hash;
    }

    internal static string Extend(string previous, string line) =>
        EmailHashing.ComputeSha256HexLower(previous + "\n" + line + "\n");

    internal static string Number(long value) => value.ToString(CultureInfo.InvariantCulture);

    internal static string Encode(string? value) =>
        value == null ? "-" : Convert.ToBase64String(Encoding.GetBytes(value));

    internal static string? Decode(string field) =>
        field == "-" ? null : Encoding.GetString(Convert.FromBase64String(field));

    internal static bool IsDigest(string value) =>
        value.Length == 64 && value.All(static c => (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f'));

    internal static int ParseCount(string value) => checked((int)ParseLength(value));

    internal static long ParseLength(string value) =>
        long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out long result)
            ? result : throw new InvalidDataException("The mailbox manifest contains an invalid count or length.");

    internal static string? ReadLine(StreamReader reader) {
        var line = new StringBuilder();
        for (int value = reader.Read(); value >= 0; value = reader.Read()) {
            if (value == '\n') return line.ToString();
            if (value == '\r' || line.Length == MaximumRowCharacters)
                throw new InvalidDataException("The mailbox manifest contains an invalid row.");
            line.Append((char)value);
        }
        if (line.Length != 0) throw new InvalidDataException("The final mailbox manifest row is incomplete.");
        return null;
    }

    public void Dispose() => _stream.Dispose();
}
