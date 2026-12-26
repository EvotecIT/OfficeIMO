using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Data;

/// <summary>Finite metadata samples for a local email-data inspection.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailDataInspectionOptions {
    /// <summary>Maximum rows retained in each sampled metadata collection.</summary>
    public int MaxSamples { get; set; } = 64;
    /// <summary>Maximum UTF-16 units in each metadata preview, without splitting surrogate pairs.</summary>
    public int MaxPreviewCharacters { get; set; } = 256;
    /// <summary>Maximum envelope headers scanned for transport signature names.</summary>
    public int MaxHeadersInspected { get; set; } = 10000;

    internal EmailDataInspectionOptions Validated() {
        if (MaxSamples <= 0 || MaxSamples > 1000) throw new ArgumentOutOfRangeException(nameof(MaxSamples));
        if (MaxPreviewCharacters <= 0 || MaxPreviewCharacters > 1024) throw new ArgumentOutOfRangeException(nameof(MaxPreviewCharacters));
        if (MaxHeadersInspected <= 0 || MaxHeadersInspected > 100000) throw new ArgumentOutOfRangeException(nameof(MaxHeadersInspected));
        return this;
    }

}
