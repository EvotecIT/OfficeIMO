using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private OfficeTextDirection _contentDirection;

    /// <summary>
    /// Direction the page content is laid out in. With <see cref="OfficeTextDirection.RightToLeft"/>, the first column of rows, tables and
    /// multi-column flow is on the right, list markers are on the right of their text, and Start alignment and start indents begin at the right edge.
    /// Left and Right alignment, borders and padding stay physical, and the reading order of tagged output does not change.
    /// The default, <see cref="OfficeTextDirection.Auto"/>, lays content out from left to right.
    /// </summary>
    public OfficeTextDirection ContentDirection {
        get => _contentDirection;
        set => _contentDirection = ValidateContentDirection(value, nameof(ContentDirection));
    }

    internal static OfficeTextDirection ValidateContentDirection(OfficeTextDirection value, string paramName) =>
        value is OfficeTextDirection.Auto or OfficeTextDirection.LeftToRight or OfficeTextDirection.RightToLeft
            ? value : throw new ArgumentOutOfRangeException(paramName, value, "Content is laid out from left to right or from right to left.");
}
