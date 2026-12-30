namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    private const int DelimiterDetectionSampleLimit = 64;

    private const int DelimiterDetectionCharacterLimit = 64 * 1024;

    private static readonly char[] DefaultDelimiterCandidates = { ',', ';', '|', '\t' };

    private static CsvLoadOptions ResolveReaderOptions(Func<TextReader> readerFactory, CsvLoadOptions options, bool useHeaderDiscoveryForDelimiterDetection = true)
    {
        if (!options.DetectDelimiter) return options;
        var resolved = options.Clone();
        resolved.Parsing = ResolveParsingSettings(readerFactory, resolved.Parsing, useHeaderDiscoveryForDelimiterDetection);
        return resolved;
    }

    private static CsvParsingSettings ResolveParsingSettings(Func<TextReader> readerFactory, CsvParsingSettings options, bool useHeaderDiscoveryForDelimiterDetection = true)
    {
        if (!options.DetectDelimiter)
        {
            return options;
        }

        var resolved = options.Clone();
        using (var reader = readerFactory())
        {
            var firstLine = reader.ReadLine();
            if (TryReadDelimiterDirective(firstLine, out var declared))
            {
                ApplyDelimiterDirective(resolved, firstLine!, declared);
                return resolved;
            }
        }

        resolved.Delimiter = DetectDelimiter(readerFactory, options, useHeaderDiscoveryForDelimiterDetection);
        resolved.DetectDelimiter = false;
        return resolved;
    }

    /// <summary>Reads the <c>sep=;</c> line that Excel accepts at the top of a CSV file.</summary>
    private static bool TryReadDelimiterDirective(string? line, out char delimiter)
    {
        delimiter = default;
        if (line is null)
        {
            return false;
        }

        var text = line.Length > 0 && line[0] == '\uFEFF' ? line.Substring(1) : line;
        if (text.Length == 7 && text[0] == '"' && text[6] == '"')
        {
            text = text.Substring(1, 5);
        }

        if (text.Length != 5 || !text.StartsWith("sep=", StringComparison.OrdinalIgnoreCase) ||
            text[4] == '"' || char.IsLetterOrDigit(text[4]))
        {
            return false;
        }

        delimiter = text[4];
        return true;
    }

    private static void ApplyDelimiterDirective(CsvParsingSettings options, string line, char delimiter)
    {
        options.Delimiter = delimiter;
        options.DetectDelimiter = false;
        // The directive is not data. A caller that already skips leading records has skipped it, and a comment
        // character that matches its first character removes it before records are counted.
        var isSkippedComment = line.TrimStart('\uFEFF')[0] == options.CommentCharacter &&
            (options.SkipCommentRows || options.HasHeaderRow && options.Headers is null && options.SkipCommentRowsBeforeHeader);
        if (options.SkipInitialRecords == 0 && !isSkippedComment)
        {
            options.SkipInitialRecords = 1;
        }
    }

    /// <summary>
    /// Settles the delimiter from a bounded prefix and returns a reader that replays it, so a stream is neither
    /// buffered whole nor read twice. Samples are parsed exactly as the records will be.
    /// </summary>
    private static TextReader ResolveLeadingRecords(TextReader reader, CsvParsingSettings options)
    {
        var prefix = ReadDetectionPrefix(reader, options, out var ended);
        var replay = new CsvPrefixTextReader(prefix, reader);
        var firstLineEnd = prefix.IndexOfAny(new[] { '\r', '\n' });
        var firstLine = firstLineEnd < 0 ? prefix : prefix.Substring(0, firstLineEnd);
        if (TryReadDelimiterDirective(firstLine, out var declared))
        {
            var configured = options.Delimiter;
            var detect = options.DetectDelimiter;
            ApplyDelimiterDirective(options, firstLine, declared);
            if (!detect)
            {
                options.Delimiter = configured;
            }

            return replay;
        }

        if (options.DetectDelimiter)
        {
            var sampleLength = ended ? prefix.Length : Math.Max(prefix.LastIndexOf('\n'), prefix.LastIndexOf('\r')) + 1;
            var sample = sampleLength == 0 ? prefix : prefix.Substring(0, sampleLength);
            if (!ended && !options.QuotesAreData)
            {
                // The prefix may end inside a quoted field. What stands before that field decides, when it can.
                var candidates = options.DelimiterCandidates is { Length: > 0 } ? options.DelimiterCandidates : DefaultDelimiterCandidates;
                var unfinished = FindUnfinishedQuotedField(prefix, candidates);
                if (unfinished > 0 && prefix.IndexOfAny(candidates, 0, unfinished) >= 0)
                {
                    sample = prefix.Substring(0, unfinished);
                }
            }

            var skip = GetInitialRecordsToSkip(options);
            options.Delimiter = SelectDetectedDelimiter(options, candidate =>
            {
                var candidateOptions = options.Clone();
                candidateOptions.Delimiter = candidate;
                candidateOptions.KeepRecoveredQuotes = true;
                candidateOptions.ParseErrors = null;
                candidateOptions.ProgressCallback = null;
                return CsvParser.Parse(new StringReader(sample), candidateOptions).Skip(skip).Take(DelimiterDetectionSampleLimit).ToArray();
            });
            options.DetectDelimiter = false;
        }

        return replay;
    }

    /// <summary>Finds the quote of a field that starts, but does not close, within the prefix. Returns -1 without one.</summary>
    private static int FindUnfinishedQuotedField(string prefix, char[] candidates)
    {
        bool EndsField(char value) => value is '\r' or '\n' || Array.IndexOf(candidates, value) >= 0;

        var atFieldStart = true;
        for (var index = 0; index < prefix.Length; index++)
        {
            var current = prefix[index];
            if (current != '"' || !atFieldStart)
            {
                atFieldStart = EndsField(current) || atFieldStart && char.IsWhiteSpace(current);
                continue;
            }

            atFieldStart = false;
            var quote = prefix.IndexOf('"', index + 1);
            while (quote >= 0 && quote + 1 < prefix.Length && prefix[quote + 1] == '"')
            {
                quote = prefix.IndexOf('"', quote + 2);
            }

            if (quote < 0)
            {
                return index;
            }

            var after = quote + 1;
            while (after < prefix.Length && !EndsField(prefix[after]) && char.IsWhiteSpace(prefix[after]))
            {
                after++;
            }

            // A quote with text after it does not close the field, so the first quote is text as well.
            if (after == prefix.Length || EndsField(prefix[after]))
            {
                index = quote;
            }
        }

        return -1;
    }

    private static string ReadDetectionPrefix(TextReader reader, CsvParsingSettings options, out bool ended)
    {
        // Without detection only the first line matters, and only when it is short enough to be a directive.
        var buffer = new char[options.DetectDelimiter ? DelimiterDetectionCharacterLimit : 16];
        var length = 0;
        ended = false;
        while (length < buffer.Length)
        {
            options.CancellationToken.ThrowIfCancellationRequested();
            var read = reader.Read(buffer, length, buffer.Length - length);
            if (read == 0)
            {
                ended = true;
                break;
            }

            length += read;
        }

        return new string(buffer, 0, length);
    }

    private static char DetectDelimiter(Func<TextReader> readerFactory, CsvParsingSettings options, bool useHeaderDiscovery)
    {
        using var reader = readerFactory();
        var samples = ReadDelimiterDetectionSamples(reader, options, useHeaderDiscovery).ToArray();
        return SelectDetectedDelimiter(samples, options);
    }

    private static char SelectDetectedDelimiter(IReadOnlyList<string> samples, CsvParsingSettings options) =>
        SelectDetectedDelimiter(options, candidate => samples.Select(sample => SplitDetectionSample(sample, candidate)).ToArray());

    private static char SelectDetectedDelimiter(CsvParsingSettings options, Func<char, IReadOnlyList<string[]>> readSamples)
    {
        var candidates = options.DelimiterCandidates is { Length: > 0 }
            ? options.DelimiterCandidates
            : DefaultDelimiterCandidates;
        var bestDelimiter = options.Delimiter;
        var bestScore = DelimiterScore.Empty;
        var splitsAroundCommas = false;

        foreach (var candidate in candidates)
        {
            var samples = readSamples(candidate);
            if (samples.Count == 0)
            {
                continue;
            }

            var score = ScoreDelimiter(samples);
            var keepsCommasInValues = candidate != ',' && KeepsCommasInValues(samples);
            var better = bestDelimiter == ',' && keepsCommasInValues ||
                (candidate != ',' || !splitsAroundCommas) && score.CompareTo(bestScore) > 0;
            if (better && score.FirstLineFieldCount > 1)
            {
                bestDelimiter = candidate;
                bestScore = score;
                splitsAroundCommas = keepsCommasInValues;
            }
        }

        return bestDelimiter;
    }

    /// <summary>
    /// Whether a delimiter other than the comma gives every record the same number of fields and leaves commas only
    /// where values have them: as the decimal sign in <c>1,5;2,5</c>, or before a space in text. A quoted comma
    /// says nothing, because it is part of the value with any delimiter.
    /// </summary>
    private static bool KeepsCommasInValues(IReadOnlyList<string[]> samples)
    {
        var decimals = 0;
        for (var row = 0; row < samples.Count; row++)
        {
            var fields = samples[row];
            if (fields.Length < 2 || fields.Length != samples[0].Length)
            {
                return false;
            }

            foreach (var field in fields)
            {
                var decimalsInField = 0;
                for (var comma = FindUnquotedComma(field, 0); comma >= 0; comma = FindUnquotedComma(field, comma + 1))
                {
                    var next = comma + 1 < field.Length ? field[comma + 1] : ' ';
                    if (comma > 0 && char.IsDigit(field[comma - 1]) && char.IsDigit(next))
                    {
                        decimalsInField++;
                    }
                    else if (!char.IsWhiteSpace(next))
                    {
                        return false;
                    }
                }

                if (decimalsInField > 1)
                {
                    return false;
                }

                decimals += decimalsInField;
            }
        }

        return decimals > 0;
    }

    /// <summary>Finds the next comma outside quotes. As in a comma-separated record, a quote opens only after a comma or at the start.</summary>
    private static int FindUnquotedComma(string field, int start)
    {
        var atValueStart = true;
        for (var index = start; index < field.Length; index++)
        {
            var current = field[index];
            if (current == ',')
            {
                return index;
            }

            if (current == '"' && atValueStart)
            {
                var close = field.IndexOf('"', index + 1);
                while (close >= 0 && close + 1 < field.Length && field[close + 1] == '"')
                {
                    close = field.IndexOf('"', close + 2);
                }

                if (close >= 0)
                {
                    index = close;
                }
            }

            atValueStart = atValueStart && char.IsWhiteSpace(current);
        }

        return -1;
    }

    private static IEnumerable<string> ReadDelimiterDetectionSamples(TextReader reader, CsvParsingSettings options, bool useHeaderDiscovery)
    {
        var candidates = options.DelimiterCandidates is { Length: > 0 }
            ? options.DelimiterCandidates
            : DefaultDelimiterCandidates;
        var recordsToSkip = GetInitialRecordsToSkip(options);
        var allowPreHeaderCommentSkip = true;
        using var records = ReadLogicalDelimiterDetectionRecords(
            reader,
            line => ShouldSkipCommentDuringDelimiterDetection(line, options, useHeaderDiscovery, allowPreHeaderCommentSkip),
            line => IsDelimiterDetectionHeaderCandidate(line, options, candidates),
            options.MaxCommentContinuationLines).GetEnumerator();
        while (records.MoveNext())
        {
            var record = records.Current;
            if (IsBlankDelimiterDetectionRecord(record, options))
            {
                if (options.AllowEmptyLines)
                {
                    if (recordsToSkip > 0)
                    {
                        recordsToSkip--;
                        continue;
                    }

                    yield return record;
                    allowPreHeaderCommentSkip = false;
                    break;
                }

                continue;
            }

            if (ShouldSkipCommentDuringDelimiterDetection(record, options, useHeaderDiscovery, allowPreHeaderCommentSkip))
            {
                continue;
            }

            if (recordsToSkip > 0)
            {
                recordsToSkip--;
                continue;
            }

            yield return record;
            allowPreHeaderCommentSkip = false;
            break;
        }

        var count = 1;
        while (count < DelimiterDetectionSampleLimit && records.MoveNext())
        {
            var record = records.Current;
            if (IsBlankDelimiterDetectionRecord(record, options) && !options.AllowEmptyLines)
            {
                continue;
            }

            if (ShouldSkipCommentDuringDelimiterDetection(record, options, useHeaderDiscovery, allowPreHeaderCommentSkip))
            {
                continue;
            }

            yield return record;
            count++;
        }
    }

    private static bool IsBlankDelimiterDetectionRecord(string record, CsvParsingSettings options) =>
        record.Length == 0 || (options.TrimWhitespace && record.Trim().Length == 0);

    private static IEnumerable<string> ReadLogicalDelimiterDetectionRecords(
        TextReader reader,
        Func<string, bool> shouldSkipRawCommentRecord,
        Func<string, bool> isHeaderCandidate,
        int maxCommentContinuationLines)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxCommentContinuationLines);

        var pendingLines = new Queue<string>();
        while (TryReadDelimiterDetectionLine(reader, pendingLines, out var line))
        {
            var inQuotes = false;
            UpdateLogicalDelimiterDetectionQuoteState(line, ref inQuotes);
            if (shouldSkipRawCommentRecord(line) && inQuotes)
            {
                SkipRawDelimiterDetectionCommentRecord(
                    reader,
                    pendingLines,
                    line,
                    isHeaderCandidate,
                    maxCommentContinuationLines);
                continue;
            }

            if (!inQuotes)
            {
                yield return line;
                continue;
            }

            var record = new StringBuilder(line);
            while (TryReadDelimiterDetectionLine(reader, pendingLines, out line))
            {
                record.Append('\n');
                record.Append(line);
                UpdateLogicalDelimiterDetectionQuoteState(line, ref inQuotes);
                if (!inQuotes)
                {
                    break;
                }
            }

            yield return record.ToString();
        }
    }

    private static bool TryReadDelimiterDetectionLine(TextReader reader, Queue<string> pendingLines, out string line)
    {
        if (pendingLines.Count > 0)
        {
            line = pendingLines.Dequeue();
            return true;
        }

        var next = reader.ReadLine();
        if (next is null)
        {
            line = string.Empty;
            return false;
        }

        line = next;
        return true;
    }

    private static void SkipRawDelimiterDetectionCommentRecord(
        TextReader reader,
        Queue<string> pendingLines,
        string firstLine,
        Func<string, bool> isHeaderCandidate,
        int maxCommentContinuationLines)
    {
        var continuations = new List<string>();
        var inQuotes = false;
        UpdateLogicalDelimiterDetectionQuoteState(firstLine, ref inQuotes);
        while (continuations.Count < maxCommentContinuationLines && reader.ReadLine() is { } next)
        {
            continuations.Add(next);
            UpdateLogicalDelimiterDetectionQuoteState(next, ref inQuotes);
            if (!inQuotes)
            {
                return;
            }

            if (!isHeaderCandidate(firstLine) && isHeaderCandidate(next))
            {
                EnqueueDelimiterDetectionContinuations(pendingLines, continuations);
                return;
            }
        }

        EnqueueDelimiterDetectionContinuations(pendingLines, continuations);
    }

    private static void EnqueueDelimiterDetectionContinuations(Queue<string> pendingLines, List<string> continuations)
    {
        foreach (var continuation in continuations)
        {
            pendingLines.Enqueue(continuation);
        }
    }

    private static bool IsLogicalDelimiterDetectionRecordComplete(string record)
    {
        var inQuotes = false;
        UpdateLogicalDelimiterDetectionQuoteState(record, ref inQuotes);
        return !inQuotes;
    }

    private static void UpdateLogicalDelimiterDetectionQuoteState(string text, ref bool inQuotes)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] != '"')
            {
                continue;
            }

            if (inQuotes && i + 1 < text.Length && text[i + 1] == '"')
            {
                i++;
                continue;
            }

            inQuotes = !inQuotes;
        }
    }

    private static bool ShouldSkipCommentDuringDelimiterDetection(string line, CsvParsingSettings options, bool useHeaderDiscovery, bool allowPreHeaderCommentSkip)
    {
        if (line.Length == 0 || line[0] != options.CommentCharacter)
        {
            return false;
        }

        var canReadW3CFieldsHeader = useHeaderDiscovery &&
            allowPreHeaderCommentSkip &&
            options.HasHeaderRow &&
            options.Headers is null &&
            options.RecognizeW3CFieldsHeader;

        var skipPreHeaderComment = allowPreHeaderCommentSkip &&
            useHeaderDiscovery &&
            options.HasHeaderRow &&
            options.Headers is null &&
            options.SkipCommentRowsBeforeHeader;

        if (!options.SkipCommentRows && !skipPreHeaderComment)
        {
            return false;
        }

        return !canReadW3CFieldsHeader || !IsW3CFieldsLine(line, options);
    }

    private static bool IsW3CFieldsLine(string line, CsvParsingSettings options) =>
        options.RecognizeW3CFieldsHeader && line.StartsWith("#Fields:", StringComparison.OrdinalIgnoreCase);

    private static bool IsDelimiterDetectionHeaderCandidate(string line, CsvParsingSettings options, IReadOnlyList<char> candidates) =>
        IsW3CFieldsLine(line, options) || candidates.Any(line.Contains);

    private static DelimiterScore ScoreDelimiter(IReadOnlyList<string[]> samples)
    {
        var firstCount = samples[0].Length;
        var matchingLines = 0;
        var usableLines = 0;
        var totalFields = 0;
        var minFields = int.MaxValue;
        var maxFields = 0;

        foreach (var sample in samples)
        {
            var count = sample.Length;
            if (count <= 1)
            {
                continue;
            }

            usableLines++;
            totalFields += count;
            minFields = Math.Min(minFields, count);
            maxFields = Math.Max(maxFields, count);

            if (count == firstCount)
            {
                matchingLines++;
            }
        }

        var spread = usableLines == 0 ? int.MaxValue : maxFields - minFields;
        return new DelimiterScore(firstCount, matchingLines, usableLines, totalFields, spread);
    }

    private static string[] SplitDetectionSample(string line, char delimiter)
    {
        var fields = new List<string>();
        var start = 0;
        var inQuotes = false;

        for (var i = 0; i < line.Length; i++)
        {
            var current = line[i];
            if (current == '"')
            {
                if (inQuotes && i + 1 < line.Length && line[i + 1] == '"')
                {
                    i++;
                    continue;
                }

                inQuotes = !inQuotes;
                continue;
            }

            if (!inQuotes && current == delimiter)
            {
                fields.Add(line.Substring(start, i - start));
                start = i + 1;
            }
        }

        fields.Add(line.Substring(start));
        return fields.ToArray();
    }

    private readonly struct DelimiterScore : IComparable<DelimiterScore>
    {
        public static readonly DelimiterScore Empty = new(1, 0, 0, 0, int.MaxValue);

        public DelimiterScore(int firstLineFieldCount, int matchingLines, int usableLines, int totalFields, int spread)
        {
            FirstLineFieldCount = firstLineFieldCount;
            MatchingLines = matchingLines;
            UsableLines = usableLines;
            TotalFields = totalFields;
            Spread = spread;
        }

        public int FirstLineFieldCount { get; }

        private int MatchingLines { get; }

        private int UsableLines { get; }

        private int TotalFields { get; }

        private int Spread { get; }

        public int CompareTo(DelimiterScore other)
        {
            // Records that agree with the first one say more than a character that is only frequent in the header.
            var comparison = MatchingLines.CompareTo(other.MatchingLines);
            if (comparison != 0)
            {
                return comparison;
            }

            comparison = FirstLineFieldCount.CompareTo(other.FirstLineFieldCount);
            if (comparison != 0)
            {
                return comparison;
            }

            comparison = UsableLines.CompareTo(other.UsableLines);
            if (comparison != 0)
            {
                return comparison;
            }

            comparison = other.Spread.CompareTo(Spread);
            if (comparison != 0)
            {
                return comparison;
            }

            return TotalFields.CompareTo(other.TotalFields);
        }
    }
}
