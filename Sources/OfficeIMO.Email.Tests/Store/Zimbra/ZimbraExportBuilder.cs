using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>
/// Builds archives in the layout of Zimbra's TGZ export: a JSON description at <c>path.meta</c> in front of the content at
/// <c>path</c>, GNU long names, the item type in the group name and the read state in the owner write bit.
/// </summary>
internal sealed class ZimbraExportBuilder {
    private readonly MemoryStream _tar = new MemoryStream();

    internal static readonly DateTimeOffset Date = new DateTimeOffset(2026, 1, 5, 9, 30, 0, TimeSpan.Zero);

    internal ZimbraExportBuilder Folder(long id, string path, long parent = 1, int view = 0, int type = 1) {
        string name = path.Substring(path.LastIndexOf('/') + 1);
        return Item(type, id, path, null, new Dictionary<string, object?> { ["parent_id"] = parent, ["name"] = name },
            view == 0 ? null : Encode(new Dictionary<string, object> { ["vt"] = view }));
    }

    internal ZimbraExportBuilder Item(int type, long id, string path, byte[]? content, Dictionary<string, object?>? fields = null,
        string? encoded = null, bool unread = false) {
        var json = new Dictionary<string, object?> {
            ["id"] = id, ["uuid"] = "00000000-0000-0000-0000-" + id.ToString("D12", CultureInfo.InvariantCulture), ["type"] = type,
            ["date"] = Date.ToUnixTimeSeconds(), ["size"] = content?.Length ?? 0, ["unread"] = unread ? 1 : 0, ["flags"] = 0,
            ["change_date"] = Date.AddHours(1).ToUnixTimeSeconds(), ["metadata"] = encoded, ["Ver"] = 10
        };
        foreach (KeyValuePair<string, object?> field in fields ?? new Dictionary<string, object?>()) json[field.Key] = field.Value;
        Member(path + ".meta", Encoding.UTF8.GetBytes(Json(json)), type: type);
        return content == null ? this : Member(path, content, unread, type: type);
    }

    internal ZimbraExportBuilder Member(string path, byte[] content, bool unread = false, char flag = '0', int type = 0, long? seconds = null) {
        byte[] name = Encoding.UTF8.GetBytes(path);
        if (name.Length > 100) {
            Header(Encoding.ASCII.GetBytes("././@LongLink"), 'L', name.Length + 1, false, 0);
            Content(name.Concat(new byte[1]).ToArray());
            name = name.Take(100).ToArray();
        }
        Header(name, flag, content.Length, unread, type, seconds);
        Content(content);
        return this;
    }

    internal byte[] ToTar(bool endMarker = true) => endMarker ? _tar.ToArray().Concat(new byte[1024]).ToArray() : _tar.ToArray();

    internal byte[] ToTgz(bool endMarker = true) => Compress(ToTar(endMarker));

    internal static byte[] Compress(byte[] bytes) {
        using var output = new MemoryStream();
        using (var gzip = new GZipStream(output, CompressionMode.Compress, leaveOpen: true)) gzip.Write(bytes, 0, bytes.Length);
        return output.ToArray();
    }

    /// <summary>Bencoding with string lengths in UTF-16 units: <c>d</c> maps, <c>l</c> lists, <c>i</c> numbers.</summary>
    internal static string Encode(object value) => value switch {
        string text => text.Length.ToString(CultureInfo.InvariantCulture) + ":" + text,
        IReadOnlyDictionary<string, object> map => "d" + string.Concat(map.OrderBy(pair => pair.Key, StringComparer.Ordinal)
            .Select(pair => Encode(pair.Key) + Encode(pair.Value))) + "e",
        IEnumerable<object> list => "l" + string.Concat(list.Select(Encode)) + "e",
        _ => "i" + System.Convert.ToString(value, CultureInfo.InvariantCulture) + "e"
    };

    private static string Json(Dictionary<string, object?> values) => "{" + string.Join(",", values.Select(pair => Quote(pair.Key) + ":" +
        (pair.Value == null ? "null" : pair.Value is string text ? Quote(text) : System.Convert.ToString(pair.Value, CultureInfo.InvariantCulture)))) + "}";

    private static string Quote(string text) => "\"" + string.Concat(text.Select(character =>
        character is '"' or '\\' ? "\\" + character : character < 32 || character > 126
            ? "\\u" + ((int)character).ToString("x4", CultureInfo.InvariantCulture) : character.ToString())) + "\"";

    private void Header(byte[] name, char flag, long size, bool unread, int type, long? seconds = null) {
        var block = new byte[512];
        name.CopyTo(block, 0);
        Octal(block, 100, 7, unread ? 0x124 : 0x1a4);
        Octal(block, 108, 7, 0);
        Octal(block, 116, 7, 0);
        Octal(block, 124, 11, size);
        Octal(block, 136, 11, seconds ?? Date.ToUnixTimeSeconds());
        block[156] = (byte)flag;
        Encoding.ASCII.GetBytes("ustar\0" + "00").CopyTo(block, 257);
        Octal(block, 329, 7, type);
        Seal(block, 0);
        _tar.Write(block, 0, block.Length);
    }

    /// <summary>Writes the checksum of a header, also after a test changed one of its fields.</summary>
    internal static void Seal(byte[] archive, int offset) {
        for (int index = 148; index < 156; index++) archive[offset + index] = 32;
        Octal(archive, offset + 148, 6, archive.Skip(offset).Take(512).Sum(static value => value));
        archive[offset + 154] = 0;
    }

    private void Content(byte[] content) {
        _tar.Write(content, 0, content.Length);
        int padding = (512 - content.Length % 512) % 512;
        _tar.Write(new byte[padding], 0, padding);
    }

    private static void Octal(byte[] block, int offset, int digits, long value) =>
        Encoding.ASCII.GetBytes(System.Convert.ToString(value, 8).PadLeft(digits, '0')).CopyTo(block, offset);
}
