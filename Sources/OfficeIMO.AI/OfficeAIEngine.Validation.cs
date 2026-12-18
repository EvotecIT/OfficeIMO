using System.Globalization;
using System.Text;
using System.Text.Json;
using OfficeIMO.Reader;

namespace OfficeIMO.AI;

public sealed partial class OfficeAIEngine {
    private sealed record ParsedBatch(IReadOnlyList<OfficeAIClaim> Claims, IReadOnlyList<OfficeAIField> Fields,
        IReadOnlyList<OfficeAIBlock> Blocks, IReadOnlyList<OfficeAITable> Tables);

    private static ParsedBatch Parse(OfficeAIExecutionResponse response, Batch batch, OfficeAIRequest request, OfficeAIDocument document,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (response is null || !response.IsComplete || string.IsNullOrWhiteSpace(response.Json)
            || response.Json.Length > request.Limits.MaxResponseCharacters)
            throw Invalid();
        try {
            using JsonDocument json = JsonDocument.Parse(response.Json, new JsonDocumentOptions { MaxDepth = 12 });
            cancellationToken.ThrowIfCancellationRequested();
            JsonElement root = json.RootElement;
            CheckObject(root, "claims", "fields", "blocks", "tables");
            int maximum = Math.Min(200, request.Limits.MaxResultItems);
            JsonElement[] claimItems = Items(root.GetProperty("claims"), maximum);
            JsonElement fieldItems = root.GetProperty("fields");
            if (request.Operation == OfficeAIOperation.ExtractFields)
                CheckObject(fieldItems, request.Fields.Select((_, index) => FieldKey(index)).ToArray());
            else if (Items(fieldItems, maximum).Length != 0) throw Invalid();
            JsonElement[] blockItems = Items(root.GetProperty("blocks"), maximum);
            JsonElement[] tableItems = Items(root.GetProperty("tables"), maximum);
            bool reasoning = request.Operation is OfficeAIOperation.Ask or OfficeAIOperation.Explain or OfficeAIOperation.Summarize;
            if ((!reasoning && claimItems.Length != 0)
                || (request.Operation != OfficeAIOperation.Parse && (blockItems.Length != 0 || tableItems.Length != 0))) throw Invalid();
            var claims = new List<OfficeAIClaim>();
            foreach (JsonElement item in claimItems) {
                cancellationToken.ThrowIfCancellationRequested();
                CheckObject(item, "text", "evidence");
                claims.Add(new(Text(item.GetProperty("text")), Citations(item.GetProperty("evidence"), batch, true, cancellationToken)));
            }
            var fields = new List<OfficeAIField>();
            for (int fieldIndex = 0; fieldIndex < request.Fields.Count; fieldIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeAIFieldDefinition definition = request.Fields[fieldIndex];
                string name = definition.Name;
                JsonElement item = fieldItems.GetProperty(FieldKey(fieldIndex));
                CheckObject(item, "status", "rawValue", "evidence");
                OfficeAIFieldStatus fieldStatus = Text(item.GetProperty("status")) switch {
                    "present" => OfficeAIFieldStatus.Present, "missing" => OfficeAIFieldStatus.Missing,
                    "ambiguous" => OfficeAIFieldStatus.Ambiguous, "conflicting" => OfficeAIFieldStatus.Conflicting, _ => throw Invalid()
                };
                JsonElement rawElement = item.GetProperty("rawValue");
                string? raw = rawElement.ValueKind == JsonValueKind.Null ? null : Text(rawElement);
                IReadOnlyList<OfficeAICitation> citations = Citations(item.GetProperty("evidence"), batch, fieldStatus != OfficeAIFieldStatus.Missing, cancellationToken);
                if (fieldStatus == OfficeAIFieldStatus.Missing && (raw is not null || citations.Count != 0)) throw Invalid();
                if (fieldStatus == OfficeAIFieldStatus.Present && raw is null) throw Invalid();
                // A text-only field value must actually occur in its quoted source. Visual readings stay review candidates.
                if (raw is not null && !citations.Any(citation => citation.Quote?.Contains(raw, StringComparison.Ordinal) == true
                    || batch.Images.ContainsKey(citation.EvidenceId))) throw Invalid();
                string? normalized = null;
                if (fieldStatus == OfficeAIFieldStatus.Present && !TryNormalize(raw!, definition, request.Culture, out normalized))
                    fieldStatus = OfficeAIFieldStatus.Invalid;
                Func<string, int, int, bool>? isComplete = definition.Type switch {
                    OfficeAIFieldType.Decimal or OfficeAIFieldType.Integer => (source, start, length) =>
                        IsCompleteNumberAt(source, start, length, CultureInfo.GetCultureInfo(request.Culture).NumberFormat, cancellationToken),
                    OfficeAIFieldType.Boolean => IsCompleteWordValueAt,
                    OfficeAIFieldType.Date => (source, start, length) =>
                        IsCompleteDateAt(source, start, length, raw!, CultureInfo.GetCultureInfo(request.Culture).DateTimeFormat),
                    _ => null
                };
                if (fieldStatus == OfficeAIFieldStatus.Present && isComplete is not null
                    && !TryValidateValueEvidence(raw!, citations, batch, document, isComplete, cancellationToken, out citations)) {
                    fieldStatus = OfficeAIFieldStatus.Invalid;
                    normalized = null;
                }
                fields.Add(new(name, definition.Type, fieldStatus, raw, normalized, citations));
            }
            var blocks = new List<OfficeAIBlock>();
            foreach (JsonElement item in blockItems) {
                cancellationToken.ThrowIfCancellationRequested();
                CheckObject(item, "kind", "text", "evidence");
                string kind = Text(item.GetProperty("kind"));
                if (kind is not ("heading" or "paragraph" or "list-item" or "caption")) throw Invalid();
                IReadOnlyList<OfficeAICitation> citations = Citations(item.GetProperty("evidence"), batch, true, cancellationToken);
                blocks.Add(new(new OfficeDocumentBlock {
                    Id = batch.Request.RequestId + "-block-" + (blocks.Count + 1), Kind = kind,
                    Text = Text(item.GetProperty("text")), Location = CommonLocation(citations)
                }, citations));
            }
            var tables = new List<OfficeAITable>();
            foreach (JsonElement item in tableItems) {
                cancellationToken.ThrowIfCancellationRequested();
                CheckObject(item, "title", "columns", "rows", "evidence");
                string title = Text(item.GetProperty("title"), allowEmpty: true);
                string[] columns = Items(item.GetProperty("columns"), request.Limits.MaxTableColumns).Select(value => Text(value, allowEmpty: true)).ToArray();
                if (columns.Length == 0) throw Invalid();
                JsonElement[] rows = Items(item.GetProperty("rows"), maximum);
                if ((long)rows.Length * columns.Length > request.Limits.MaxTableCells) throw Invalid();
                var values = new List<IReadOnlyList<string>>();
                foreach (JsonElement row in rows) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string[] cells = Items(row, request.Limits.MaxTableColumns).Select(value => Text(value, allowEmpty: true)).ToArray();
                    if (cells.Length != columns.Length) throw Invalid();
                    values.Add(Array.AsReadOnly(cells));
                }
                IReadOnlyList<OfficeAICitation> citations = Citations(item.GetProperty("evidence"), batch, true, cancellationToken);
                tables.Add(new(new ReaderTable { Title = title, Kind = "ai-proposed", Columns = Array.AsReadOnly(columns),
                    Rows = values.AsReadOnly(), TotalRowCount = values.Count,
                    Location = CommonLocation(citations) }, citations));
            }
            return new(claims.AsReadOnly(), fields.AsReadOnly(), blocks.AsReadOnly(), tables.AsReadOnly());
        } catch (JsonException) { throw Invalid(); }
          catch (InvalidOperationException) { throw Invalid(); }
          catch (KeyNotFoundException) { throw Invalid(); }
    }

    private static IReadOnlyList<OfficeAICitation> Citations(JsonElement element, Batch batch, bool required, CancellationToken cancellationToken) {
        JsonElement[] items = Items(element, 32);
        if (required && items.Length == 0) throw Invalid();
        var citations = new List<OfficeAICitation>();
        var unique = new HashSet<(string, string?)>();
        foreach (JsonElement item in items) {
            cancellationToken.ThrowIfCancellationRequested();
            CheckObject(item, "id", "quote");
            string id = Text(item.GetProperty("id"));
            JsonElement quoteElement = item.GetProperty("quote");
            string? quote = quoteElement.ValueKind == JsonValueKind.Null ? null : Text(quoteElement);
            if (!unique.Add((id, quote))) throw Invalid();
            if (batch.Evidence.TryGetValue(id, out OfficeAIEvidence? observation)) {
                if (quote is null || !observation.Text.Contains(quote, StringComparison.Ordinal)) throw Invalid();
                EvidenceSlice slice = batch.Slices.TryGetValue(id, out var fragment) ? fragment : new(id, 0, observation.Text.Length);
                citations.Add(new(slice.OriginalId, observation.PageNumber, quote, true) {
                    QuoteStart = slice.Start + observation.Text.IndexOf(quote, StringComparison.Ordinal),
                    Recognition = observation.Recognition,
                    SourceLocation = observation.SourceLocation
                });
            } else if (batch.Images.TryGetValue(id, out OfficeAIImage? image)) {
                if (quote is not null) throw Invalid();
                citations.Add(new(id, image.PageNumber, null, false));
            } else throw Invalid();
        }
        return citations.AsReadOnly();
    }

    private static ReaderLocation CommonLocation(IReadOnlyList<OfficeAICitation> citations) {
        OfficeAICitation first = citations[0];
        string? path = first.SourceLocation?.Path;
        if (citations.Any(citation => citation.SourceLocation?.Path != path)) return new();
        OfficeAISourceLocation? location = first.SourceLocation;
        bool samePage = citations.All(citation => citation.PageNumber == first.PageNumber);
        bool sameSlide = citations.All(citation => citation.SourceLocation?.Slide == location?.Slide);
        bool sameSheet = citations.All(citation => citation.SourceLocation?.Sheet == location?.Sheet);
        bool sameTable = samePage && sameSlide && sameSheet
            && citations.All(citation => citation.SourceLocation?.TableIndex == location?.TableIndex);
        return new() {
            Path = path,
            PageNumber = samePage ? first.PageNumber : null,
            Slide = sameSlide ? location?.Slide : null,
            Sheet = sameSheet ? location?.Sheet : null,
            A1Range = sameTable && citations.All(citation => citation.SourceLocation?.A1Range == location?.A1Range) ? location?.A1Range : null,
            TableIndex = sameTable ? location?.TableIndex : null
        };
    }

    private static void CheckObject(JsonElement item, params string[] names) {
        if (item.ValueKind != JsonValueKind.Object) throw Invalid();
        var expected = names.ToHashSet(StringComparer.Ordinal);
        foreach (JsonProperty property in item.EnumerateObject()) if (!expected.Remove(property.Name)) throw Invalid();
        if (expected.Count != 0) throw Invalid();
    }

    private static JsonElement[] Items(JsonElement item, int maximum) {
        if (item.ValueKind != JsonValueKind.Array || item.GetArrayLength() > maximum) throw Invalid();
        return item.EnumerateArray().ToArray();
    }

    private static string Text(JsonElement element, bool allowEmpty = false) {
        if (element.ValueKind != JsonValueKind.String) throw Invalid();
        string value = element.GetString()!;
        if ((!allowEmpty && string.IsNullOrWhiteSpace(value)) || value.EnumerateRunes().Count() > MaxOutputStringLength || value.Contains('\0')) throw Invalid();
        return value;
    }

    private static InvalidDataException Invalid() => new("The provider response does not satisfy the document result contract.");

    private static bool TryNormalize(string raw, OfficeAIFieldDefinition definition, string cultureName, out string? normalized) {
        CultureInfo culture = CultureInfo.GetCultureInfo(cultureName);
        normalized = null;
        switch (definition.Type) {
            case OfficeAIFieldType.String: normalized = raw; return true;
            case OfficeAIFieldType.Decimal:
                if (!ValidGrouping(raw, culture.NumberFormat) || !decimal.TryParse(raw,
                    NumberStyles.AllowLeadingWhite | NumberStyles.AllowTrailingWhite | NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands,
                    culture, out decimal number) || !IsExactDecimal(raw, number, culture.NumberFormat)) return false;
                normalized = number.ToString(CultureInfo.InvariantCulture); return true;
            case OfficeAIFieldType.Integer:
                if (!ValidGrouping(raw, culture.NumberFormat)
                    || !long.TryParse(raw, NumberStyles.Integer | NumberStyles.AllowThousands, culture, out long integer)) return false;
                normalized = integer.ToString(CultureInfo.InvariantCulture); return true;
            case OfficeAIFieldType.Boolean:
                if (!bool.TryParse(raw, out bool boolean)) return false;
                normalized = boolean ? "true" : "false"; return true;
            case OfficeAIFieldType.Date:
                if (!HasCompleteDateFormat(definition.DateFormat!, culture)
                    || !DateOnly.TryParseExact(raw, definition.DateFormat, culture, DateTimeStyles.None, out DateOnly date)) return false;
                normalized = date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture); return true;
            default: return false;
        }
    }

    private static bool ValidGrouping(string raw, NumberFormatInfo format) {
        string value = raw.Trim();
        if (value.StartsWith(format.NegativeSign, StringComparison.Ordinal)) value = value[format.NegativeSign.Length..];
        else if (format.PositiveSign.Length > 0 && value.StartsWith(format.PositiveSign, StringComparison.Ordinal)) value = value[format.PositiveSign.Length..];
        string separator = format.NumberGroupSeparator;
        // .NET accepts an ordinary space for a locale's non-breaking-space group separator.
        if (separator == "\u00a0" || separator == "\u202f") value = value.Replace(" ", separator, StringComparison.Ordinal);
        string integer = value.Split(format.NumberDecimalSeparator, StringSplitOptions.None)[0];
        if (separator.Length == 0 || !integer.Contains(separator, StringComparison.Ordinal)) return true;
        string[] groups = integer.Split(separator, StringSplitOptions.None);
        int[] sizes = format.NumberGroupSizes;
        int sizeIndex = 0;
        for (int index = groups.Length - 1; index > 0; index--) {
            int required = sizes.Length == 0 ? 0 : sizes[sizeIndex];
            if (required == 0 || groups[index].Length != required) return false;
            if (sizeIndex + 1 < sizes.Length) sizeIndex++;
        }
        int leadingMaximum = sizes.Length == 0 ? 0 : sizes[sizeIndex];
        return groups[0].Length > 0 && (leadingMaximum == 0 || groups[0].Length <= leadingMaximum);
    }

    private static IReadOnlyList<OfficeAIField> MergeFields(List<OfficeAIField> fields, IReadOnlyList<OfficeAIFieldDefinition> definitions,
        CancellationToken cancellationToken) {
        var results = new List<OfficeAIField>();
        foreach (OfficeAIFieldDefinition definition in definitions) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeAIField[] candidates = fields.Where(field => field.Name == definition.Name && field.Status != OfficeAIFieldStatus.Missing).ToArray();
            if (candidates.Length == 0) {
                results.Add(new(definition.Name, definition.Type, OfficeAIFieldStatus.Missing, null, null, Array.Empty<OfficeAICitation>()));
                continue;
            }
            OfficeAIField first = candidates[0];
            bool conflict = candidates.Any(field => field.Status == OfficeAIFieldStatus.Conflicting)
                || candidates.Where(field => field.RawValue is not null).Select(field => field.NormalizedValue ?? field.RawValue).Distinct(StringComparer.Ordinal).Count() > 1;
            OfficeAIFieldStatus status = conflict ? OfficeAIFieldStatus.Conflicting
                : candidates.Any(field => field.Status == OfficeAIFieldStatus.Ambiguous) ? OfficeAIFieldStatus.Ambiguous
                : candidates.Any(field => field.Status == OfficeAIFieldStatus.Invalid) ? OfficeAIFieldStatus.Invalid : first.Status;
            results.Add(first with { Status = status, NormalizedValue = status == OfficeAIFieldStatus.Present ? first.NormalizedValue : null,
                RawValue = conflict ? null : first.RawValue,
                Citations = Array.AsReadOnly(candidates.SelectMany(field => field.Citations).Distinct().ToArray()) });
        }
        return results.AsReadOnly();
    }
}
