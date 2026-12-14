using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

public sealed partial class RtfLosslessEditor {
    /// <summary>
    /// Adds, replaces, or removes root document paper size controls while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetPageSize(OfficeLength? width, OfficeLength? height) {
        ValidatePositive(width, nameof(width), "Paper width must be greater than zero.");
        ValidatePositive(height, nameof(height), "Paper height must be greater than zero.");

        RtfGroup root = SetRootControl(_syntaxTree.Root, "paperw", width, SingleControlName("paperw"));
        root = SetRootControl(root, "paperh", height, SingleControlName("paperh"));
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds, replaces, or removes root printer paper metadata controls while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetPrinterPaper(int? paperSize = null, int? firstPageSource = null, int? otherPagesSource = null) {
        ValidateNonNegative(paperSize, nameof(paperSize));
        ValidateNonNegative(firstPageSource, nameof(firstPageSource));
        ValidateNonNegative(otherPagesSource, nameof(otherPagesSource));

        RtfGroup root = SetRootControl(_syntaxTree.Root, "psz", paperSize, SingleControlName("psz"));
        root = SetRootControl(root, "binfsxn", firstPageSource, SingleControlName("binfsxn"));
        root = SetRootControl(root, "binsxn", otherPagesSource, SingleControlName("binsxn"));
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds, replaces, or removes root document margin controls while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetMargins(OfficeLength? left = null, OfficeLength? right = null, OfficeLength? top = null, OfficeLength? bottom = null) {
        ValidateNonNegative(left, nameof(left));
        ValidateNonNegative(right, nameof(right));
        ValidateNonNegative(top, nameof(top));
        ValidateNonNegative(bottom, nameof(bottom));

        RtfGroup root = SetRootControl(_syntaxTree.Root, "margl", left, SingleControlName("margl"));
        root = SetRootControl(root, "margr", right, SingleControlName("margr"));
        root = SetRootControl(root, "margt", top, SingleControlName("margt"));
        root = SetRootControl(root, "margb", bottom, SingleControlName("margb"));
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds, replaces, or removes the root document gutter width while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetGutterWidth(OfficeLength? gutterWidth) {
        ValidateNonNegative(gutterWidth, nameof(gutterWidth));

        RtfGroup root = SetRootControl(_syntaxTree.Root, "gutter", gutterWidth, SingleControlName("gutter"));
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds, replaces, or removes root header and footer distance controls while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetHeaderFooterDistance(OfficeLength? headerDistance = null, OfficeLength? footerDistance = null) {
        ValidateNonNegative(headerDistance, nameof(headerDistance));
        ValidateNonNegative(footerDistance, nameof(footerDistance));

        RtfGroup root = SetRootControl(_syntaxTree.Root, "headery", headerDistance, SingleControlName("headery"));
        root = SetRootControl(root, "footery", footerDistance, SingleControlName("footery"));
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds or removes the root landscape orientation control while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetLandscape(bool enabled = true) {
        RtfGroup root = SetRootToggleControl(_syntaxTree.Root, "landscape", enabled);
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds or removes the root different-first-page header/footer control while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDifferentFirstPageHeaderFooter(bool enabled = true) {
        RtfGroup root = SetRootToggleControl(_syntaxTree.Root, "titlepg", enabled);
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    /// <summary>
    /// Adds or removes the root right-to-left gutter control while preserving untouched RTF syntax.
    /// </summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetRtlGutter(bool enabled = true) {
        RtfGroup root = SetRootToggleControl(_syntaxTree.Root, "rtlgutter", enabled);
        _syntaxTree = new RtfSyntaxTree(root, _syntaxTree.Diagnostics);
    }

    private static RtfGroup SetRootToggleControl(RtfGroup root, string controlName, bool enabled) {
        if (enabled) {
            return SetRootControl(root, controlName, (int?)null, SingleControlName(controlName));
        }

        var children = new List<RtfNode>(root.Children);
        RemoveRootControls(children, SingleControlName(controlName));
        return new RtfGroup(root.Position, children);
    }

    private static void ValidatePositive(OfficeLength? value, string parameterName, string message) {
        if (value.HasValue && (value.Value.ToTwips() <= 0 || value.Value.ToTwips() > int.MaxValue)) {
            throw new ArgumentOutOfRangeException(parameterName, message);
        }
    }

    private static void ValidatePositive(int? value, string parameterName, string message) {
        if (value.HasValue && value.Value <= 0) {
            throw new ArgumentOutOfRangeException(parameterName, message);
        }
    }
}
