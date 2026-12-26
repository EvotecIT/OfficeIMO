using System.Text.Json.Serialization;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

/// <summary>What one parser understood of one message, in terms that every compared parser has.</summary>
internal sealed class MailObservation {
    public string? Error { get; set; }
    public List<string> HeaderNames { get; set; } = [];
    public string? Subject { get; set; }
    public string? MessageId { get; set; }
    public string? Date { get; set; }
    public List<AddressObservation> From { get; set; } = [];
    public List<AddressObservation> To { get; set; } = [];
    public List<AddressObservation> Cc { get; set; } = [];
    public List<AddressObservation> Bcc { get; set; } = [];
    public List<AddressObservation> ReplyTo { get; set; } = [];
    public string? Text { get; set; }
    public string? Html { get; set; }
    public List<LeafObservation> Leaves { get; set; } = [];
}

internal sealed class AddressObservation {
    public string Name { get; set; } = string.Empty;
    public string Address { get; set; } = string.Empty;
}

/// <summary>A part that holds content instead of other parts.</summary>
internal sealed class LeafObservation {
    public string Type { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    [JsonPropertyName("body")] public bool IsBody { get; set; }
    /// <summary>-1 when the parser does not give the decoded bytes of this kind of part.</summary>
    public long Size { get; set; } = -1;
    public string Sha256 { get; set; } = string.Empty;
    public MailObservation? Message { get; set; }
}
