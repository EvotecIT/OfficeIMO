namespace OfficeIMO.Excel;

/// <summary>Receives the current typed cell without retaining source rows or boxing primitive values.</summary>
internal abstract class ExcelTabularRowSink : IDisposable {
    protected int Column { get; private set; }
    protected uint Style { get; private set; }
    internal void BeginCell(int column, uint style) { Column = column; Style = style; }
    internal abstract void BeginRow(int oneBasedRow);
    internal abstract void EndRow();
    internal abstract void WriteText(string value);
    internal abstract void WriteNumber(double value);
    internal abstract void WriteBoolean(bool value);
    internal abstract void WriteBlank();
    /// <summary>Encodes a formula before its cell begins; null when it is left out.</summary>
    /// <exception cref="OfficeConversionException">The format can't hold the formula.</exception>
    internal abstract byte[]? EncodeFormula(string formula, int row, int column);
    internal abstract void WriteFormula(byte[] encoded);
    internal abstract void Complete();
    public abstract void Dispose();
}
