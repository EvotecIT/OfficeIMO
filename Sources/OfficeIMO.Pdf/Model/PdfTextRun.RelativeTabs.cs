namespace OfficeIMO.Pdf;

public sealed partial class PdfTextRun {
    /// <summary>A source positional tab follows its paragraph frame when the available width changes.</summary>
    internal (double Fraction, double Offset)? RelativeTabStop {
        get => _rare?.RelativeTabStop;
        private set { if (_rare != null || value != null) EditRare().RelativeTabStop = value; }
    }

    internal PdfTextRun WithRelativeTabFrom(PdfTextRun source) {
        RelativeTabStop = source.RelativeTabStop;
        return this;
    }
    internal static PdfTextRun RelativeTab(PdfTabAlignment alignment, PdfTabLeaderStyle leader, double fraction, double offset, PdfTextRun? style = null) {
        if (fraction < 0D || fraction > 1D || double.IsNaN(fraction) || double.IsInfinity(fraction))
            throw new System.ArgumentOutOfRangeException(nameof(fraction));
        if (double.IsNaN(offset) || double.IsInfinity(offset))
            throw new System.ArgumentOutOfRangeException(nameof(offset));
        PdfTextRun tab = style == null ? Tab(leader, alignment)
            : style.CopyRunFormattingTo(new PdfTextRun("\t", style.Bold, style.Underline, style.Color, style.Italic, style.Strikethrough, style.FontSize,
                style.StandardFont, baseline: style.Baseline, tabLeader: leader, tabAlignment: alignment, backgroundColor: style.BackgroundColor,
                fontFamily: style.FontFamily, underlineStyle: style.UnderlineStyle, strikethroughStyle: style.StrikethroughStyle, decorationColor: style.DecorationColor));
        tab.RelativeTabStop = (fraction, offset);
        return tab;
    }
}
