namespace OfficeIMO.Pdf;

/// <summary>One stable reason supporting or weakening an inferred PDF artifact.</summary>
public sealed class PdfInferenceEvidence {
    /// <summary>Creates diagnostic evidence with a normalized contribution.</summary>
    public PdfInferenceEvidence(string code, string message, double contribution) {
        Guard.NotNullOrWhiteSpace(code, nameof(code));
        Guard.NotNullOrWhiteSpace(message, nameof(message));
        if (double.IsNaN(contribution) || double.IsInfinity(contribution) || contribution < -1D || contribution > 1D) throw new ArgumentOutOfRangeException(nameof(contribution));
        Code = code; Message = message; Contribution = contribution;
    }
    /// <summary>Stable machine-readable reason code.</summary>
    public string Code { get; }
    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }
    /// <summary>Normalized contribution from -1 (weakening) to 1 (supporting).</summary>
    public double Contribution { get; }
}

/// <summary>Evidence for one region's inferred position in page reading order.</summary>
public sealed class PdfReadingOrderEvidence {
    internal PdfReadingOrderEvidence(int index, PdfUnderstandingRegion region, double confidence, IReadOnlyList<PdfInferenceEvidence> evidence) {
        Index = index; Region = region; Confidence = confidence; Evidence = evidence;
    }
    /// <summary>Zero-based inferred reading position.</summary>
    public int Index { get; }
    /// <summary>Region assigned to this reading position.</summary>
    public PdfUnderstandingRegion Region { get; }
    /// <summary>Normalized confidence from 0 to 1.</summary>
    public double Confidence { get; }
    /// <summary>Diagnostic evidence supporting the order.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }
}

internal static class PdfInference {
    internal static double Clamp(double value) => value <= 0D ? 0D : value >= 1D ? 1D : value;

    internal static IReadOnlyList<PdfInferenceEvidence> Snapshot(IEnumerable<PdfInferenceEvidence>? evidence) =>
        evidence is SingleEvidenceSnapshot snapshot ? snapshot : evidence?.ToArray() ?? Array.Empty<PdfInferenceEvidence>();

    [ThreadStatic] private static SingleEvidenceSnapshot? s_last;

    /// <summary>
    /// A snapshot for lines and regions. Most of a page's rest on the same single reason, so equal neighbours share one.
    /// Semantic elements must not: list items join the reasons of their parts and count equal ones separately.
    /// </summary>
    internal static IReadOnlyList<PdfInferenceEvidence> SharedSnapshot(IEnumerable<PdfInferenceEvidence>? evidence) =>
        evidence is not PdfInferenceEvidence[] { Length: 1 } single || single[0] is null ? Snapshot(evidence)
            : s_last is { } last && last.Matches(single[0]) ? last
            : s_last = new SingleEvidenceSnapshot(single[0]);

    internal static IReadOnlyList<PdfInferenceEvidence> SingleEvidence(PdfInferenceEvidence evidence) =>
        new SingleEvidenceSnapshot(evidence);

    internal sealed class SingleEvidenceSnapshot(PdfInferenceEvidence evidence) : IReadOnlyList<PdfInferenceEvidence> {
        public int Count => 1;

        internal PdfInferenceEvidence Evidence => evidence;

        internal bool Matches(PdfInferenceEvidence other) => ReferenceEquals(evidence, other) ||
            string.Equals(evidence.Code, other.Code, StringComparison.Ordinal) &&
            string.Equals(evidence.Message, other.Message, StringComparison.Ordinal) &&
            BitConverter.DoubleToInt64Bits(evidence.Contribution) == BitConverter.DoubleToInt64Bits(other.Contribution);

        public PdfInferenceEvidence this[int index] => index == 0 ? evidence : throw new ArgumentOutOfRangeException(nameof(index));

        public IEnumerator<PdfInferenceEvidence> GetEnumerator() {
            yield return evidence;
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
