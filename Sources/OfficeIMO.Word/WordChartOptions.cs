namespace OfficeIMO.Word;

/// <summary>Controls the title, size and frame of an editable Word chart.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WordChartOptions : OfficeChartOptions {
    /// <summary>Gets or sets whether the native chart frame has rounded corners.</summary>
    public bool RoundedCorners { get; set; }
}
