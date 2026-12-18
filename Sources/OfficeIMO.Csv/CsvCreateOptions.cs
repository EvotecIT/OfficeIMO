#nullable enable

using System.Globalization;
using System.Text;

namespace OfficeIMO.Csv;

/// <summary>
/// Options for <see cref="CsvDocument.Create(CsvCreateOptions?)"/>: the dialect a new document starts with. The values become the
/// document's <see cref="CsvDocument.Delimiter"/>, <see cref="CsvDocument.Culture"/> and <see cref="CsvDocument.Encoding"/>,
/// which saving uses unless the save options set them.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class CsvCreateOptions
{
    /// <summary>Single-character delimiter, or <see langword="null"/> for a comma. Ignored when <see cref="DelimiterText"/> is set.</summary>
    public char? Delimiter { get; set; }

    /// <summary>Multi-character delimiter, or <see langword="null"/> to use <see cref="Delimiter"/>.</summary>
    public string? DelimiterText { get; set; }

    /// <summary>Culture for typed values, or <see langword="null"/> for the invariant culture.</summary>
    [PowerForge.Fluent.NoFluent]
    public CultureInfo? Culture { get; set; }

    /// <summary>Text encoding, or <see langword="null"/> for UTF-8 without a byte order mark.</summary>
    public Encoding? Encoding { get; set; }
}
