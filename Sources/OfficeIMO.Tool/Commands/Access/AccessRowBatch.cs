using System.Globalization;
using System.Text;
using OfficeIMO.Internal;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Access;

namespace OfficeIMO.Tool.Commands.Access;

internal sealed record AccessEditResult(int SchemaVersion, string SourceSha256, string Profile, int Inserts, int Updates,
    int Deletes, bool Written);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record AccessEditItem([property: JsonRequired] string Table, [property: JsonRequired] string Operation,
    [property: JsonRequired] int Key, JsonElement Values);

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase)]
[JsonSerializable(typeof(AccessEditItem[]))]
internal sealed partial class AccessEditJsonContext : JsonSerializerContext;

// CLI and MCP share one scalar wire contract. The document owns schema checks, constraints and rollback.
internal static class AccessRowBatch {
    private const int MaximumBytes = 1_048_576;
    internal static string ReadFile(string path, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        string physical = OfficePathIdentity.ResolvePhysicalPath(path);
        using var input = OfficePathIdentity.OpenRegularFileForRead(physical, Path.GetDirectoryName(physical)!, 81920);
        if (input.Length > MaximumBytes) throw new InvalidDataException("Access edits exceed 1 MiB.");
        byte[] bytes = new byte[checked((int)input.Length)];
        token.ThrowIfCancellationRequested();
        input.ReadExactly(bytes);
        if (input.ReadByte() != -1) throw new InvalidDataException("The edit file changed during the read.");
        return new UTF8Encoding(false, true).GetString(bytes).TrimStart('\uFEFF');
    }

    internal static AccessEditResult Apply(AccessDocument document, string json, string destination, CancellationToken token) {
        var ext = document.Format == AccessFileFormat.Mdb ? ".mdb" : ".accdb";
        if (!Path.GetExtension(destination).Equals(ext, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Use the original database format for the edited copy.");
        if (File.Exists(destination) || Directory.Exists(destination))
            throw new IOException("The edit destination already exists.");
        if (string.IsNullOrWhiteSpace(json) || Encoding.UTF8.GetByteCount(json) > MaximumBytes)
            throw new InvalidDataException("Supply an Access edit array of at most 1 MiB.");
        int inserts = 0, updates = 0, deletes = 0;
        try {
            using var data = JsonDocument.Parse(json, new JsonDocumentOptions { MaxDepth = 5, AllowDuplicateProperties = false });
            if (data.RootElement.ValueKind != JsonValueKind.Array || data.RootElement.GetArrayLength() is < 1 or > 10000)
                throw new InvalidDataException("Supply between 1 and 10,000 row edits.");
            var changes = data.RootElement.Deserialize(AccessEditJsonContext.Default.AccessEditItemArray)!;
            using var scope = document.BeginUpdate();
            foreach (var group in changes.GroupBy(edit => edit?.Table ?? throw new InvalidDataException("A table is required."),
                StringComparer.OrdinalIgnoreCase)) {
                token.ThrowIfCancellationRequested();
                var table = document.Tables[group.Key];
                var operations = new List<AccessRowEdit>();
                foreach (var edit in group) {
                    token.ThrowIfCancellationRequested();
                    switch (edit.Operation) {
                        case "delete" when edit.Values.ValueKind == JsonValueKind.Undefined:
                            operations.Add(AccessRowEdit.Delete(edit.Key)); deletes++; break;
                        case "insert":
                            operations.Add(AccessRowEdit.Insert(edit.Key, ReadValues(table, edit.Values))); inserts++; break;
                        case "update":
                            operations.Add(AccessRowEdit.Update(edit.Key, ReadValues(table, edit.Values))); updates++; break;
                        default:
                            throw new InvalidDataException("Choose insert or update with values, or delete without values.");
                    }
                }
                table.EditRows(operations, token);
            }
            scope.Commit(token);
        } catch (Exception exception) when (exception is JsonException or FormatException or OverflowException) {
            throw new InvalidDataException("Invalid Access edit JSON or field representation.", exception);
        }
        document.AssessSave(destination, cancellationToken: token).ThrowIfLoss();
        return new AccessEditResult(1, document.Inspection!.Sha256, document.Profile.ToString(), inserts, updates, deletes, false);
    }

    // GetDecimal can round a JSON number to fit 96 bits. Compare normalized base-10 values
    // without expanding an untrusted exponent or converting through a binary float.
    private static decimal ReadDecimal(JsonElement value) {
        decimal parsed = value.GetDecimal();
        if (Normalize(value.GetRawText()) != Normalize(parsed.ToString(CultureInfo.InvariantCulture)))
            throw new InvalidDataException("This number cannot be represented exactly as a decimal.");
        return parsed;

        static (bool Negative, string Digits, long Exponent) Normalize(string number) {
            int e = number.AsSpan().IndexOfAny('e', 'E');
            long exponent = 0;
            if (e >= 0) {
                exponent = int.Parse(number.AsSpan(e + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
                number = number[..e];
            }
            int point = number.IndexOf('.');
            if (point >= 0) {
                exponent -= number.Length - point - 1;
                number = number.Remove(point, 1);
            }
            string digits = number.TrimStart('-').TrimStart('0');
            if (digits.Length == 0) return (false, "0", 0);
            string significant = digits.TrimEnd('0');
            return (number[0] == '-', significant, exponent + digits.Length - significant.Length);
        }
    }

    private static DateTime ReadLocalDateTime(JsonElement value) {
        var parsed = value.GetDateTime();
        if (parsed.Kind != DateTimeKind.Unspecified)
            throw new InvalidDataException("Omit time zone offsets from local Access dates.");
        string text = value.GetString()!;
        int point = text.IndexOf('.');
        if (point >= 0 && text.Length > point + 8 && text.AsSpan(point + 8).ContainsAnyExcept('0'))
            throw new InvalidDataException("The timestamp contains precision finer than one tick.");
        return parsed;
    }

    private static AccessRowValues ReadValues(AccessTable table, JsonElement fields) {
        if (fields.ValueKind != JsonValueKind.Object) throw new InvalidDataException("Expected a JSON object of field values.");
        var row = new AccessRowValues();
        foreach (var field in fields.EnumerateObject()) {
            var column = table.Columns[field.Name];
            var value = field.Value;
            row.Add(column.Name, value.ValueKind == JsonValueKind.Null ? null : column.DataType switch {
                AccessDataType.ShortText or AccessDataType.LongText => value.GetString(),
                AccessDataType.Boolean => value.GetBoolean(),
                AccessDataType.Byte => value.GetByte(),
                AccessDataType.Int16 => value.GetInt16(),
                AccessDataType.Int32 => value.GetInt32(),
                AccessDataType.Int64 => value.GetInt64(),
                AccessDataType.Single => value.GetSingle(),
                AccessDataType.Double => value.GetDouble(),
                AccessDataType.Currency or AccessDataType.Decimal => ReadDecimal(value),
                AccessDataType.Guid => value.GetGuid(),
                AccessDataType.DateTime => ReadLocalDateTime(value),
                _ => throw new NotSupportedException("Choose a supported scalar field and omit offsets from local dates.")
            });
        }
        return row;
    }
}
