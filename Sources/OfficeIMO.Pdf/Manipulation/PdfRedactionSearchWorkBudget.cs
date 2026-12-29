using System.Diagnostics;
using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf;

/// <summary>Bounds one search phase of a redaction. The allowance grows with the pages, so a long document gets the same share per page.</summary>
internal sealed class PdfRedactionSearchWorkBudget {
    private const long BaseWorkUnits = 20_000_000L, WorkUnitsPerPage = 50_000L;
    private static readonly TimeSpan BaseElapsed = TimeSpan.FromSeconds(30), ElapsedPerPage = TimeSpan.FromMilliseconds(100);
    private readonly TimeSpan _maximumElapsed;
    private readonly Stopwatch _elapsed = Stopwatch.StartNew();
    private readonly string _phase;
    private long _remaining;

    internal PdfRedactionSearchWorkBudget(string phase, int pageCount = 1) {
        _phase = phase;
        int furtherPages = Math.Max(0, pageCount - 1);
        _remaining = BaseWorkUnits + furtherPages * WorkUnitsPerPage;
        _maximumElapsed = BaseElapsed + TimeSpan.FromTicks(furtherPages * ElapsedPerPage.Ticks);
    }

    internal bool IsExceeded { get; private set; }

    internal void Charge(long work) {
        if (work < 0 || work > _remaining || _elapsed.Elapsed >= _maximumElapsed) {
            IsExceeded = true;
            throw new InvalidDataException("PDF redaction " + _phase + " exceeds its logical text work limit.");
        }
        _remaining -= work;
    }

    internal void ChargeTextScan(string text, string criterion) =>
        Charge((long)text.Length + criterion.Length + 1L);

    internal bool IsMatch(Regex regex, string text) {
        ChargeTextScan(text, regex.ToString());
        Regex bounded = BoundRegex(regex);
        bool matched;
        try {
            matched = bounded.IsMatch(text);
        } catch (RegexMatchTimeoutException) when (_elapsed.Elapsed >= _maximumElapsed) {
            Charge(0L);
            throw;
        }
        Charge(0L);
        return matched;
    }

    internal IEnumerable<Match> Matches(Regex regex, string text) {
        ChargeTextScan(text, regex.ToString());
        Regex bounded = BoundRegex(regex);
        for (Match match = bounded.Match(text); match.Success; match = match.NextMatch()) {
            Charge(1L);
            yield return match;
        }
        Charge(0L);
    }

    private Regex BoundRegex(Regex regex) {
        TimeSpan remaining = _maximumElapsed - _elapsed.Elapsed;
        if (remaining <= TimeSpan.Zero) Charge(0L);
        // One expression never gets more than the base time, however long the document is.
        if (remaining > BaseElapsed) remaining = BaseElapsed;
        return regex.MatchTimeout <= TimeSpan.Zero || regex.MatchTimeout > remaining
            ? new Regex(regex.ToString(), regex.Options, remaining)
            : regex;
    }
}
