using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Adds a simple AcroForm text field at the current flow position.</summary>
    internal PdfDocument TextField(string name, OfficeLength? width = null, OfficeLength? height = null, string value = "", OfficeAlignment alignment = OfficeAlignment.Start, OfficeLength? fontSize = null, OfficeLength? spacingBefore = null, OfficeLength? spacingAfter = null, PdfFormFieldStyle? style = null) {
        AddBlock(new TextFieldBlock(name, width?.ToPoints(), (height ?? OfficeLength.Points(22)).ToPoints(), value, Directed(alignment), (fontSize ?? OfficeLength.Points(10)).ToPoints(), (spacingBefore ?? OfficeLength.Zero).ToPoints(), (spacingAfter ?? OfficeLength.Points(6)).ToPoints(), style));
        return this;
    }

    /// <summary>Adds an empty signature field at the current flow position.</summary>
    internal PdfDocument SignatureField(string name, OfficeLength? width = null, OfficeLength? height = null, OfficeAlignment alignment = OfficeAlignment.Start, OfficeLength? spacingBefore = null, OfficeLength? spacingAfter = null, PdfFormFieldStyle? style = null) {
        AddBlock(new SignatureFieldBlock(name, width?.ToPoints(), (height ?? OfficeLength.Points(54)).ToPoints(), Directed(alignment), (spacingBefore ?? OfficeLength.Zero).ToPoints(), (spacingAfter ?? OfficeLength.Points(6)).ToPoints(), style));
        return this;
    }

    /// <summary>Adds a simple AcroForm check box at the current flow position.</summary>
    internal PdfDocument CheckBox(string name, bool isChecked = false, double size = 14, OfficeAlignment alignment = OfficeAlignment.Start, double spacingBefore = 0, double spacingAfter = 6, string checkedValueName = "Yes", PdfFormFieldStyle? style = null) {
        Guard.Positive(size, nameof(size));
        AddBlock(new CheckBoxBlock(name, isChecked, size, Directed(alignment), spacingBefore, spacingAfter, checkedValueName, style));
        return this;
    }

    /// <summary>Adds a simple AcroForm choice field at the current flow position.</summary>
    internal PdfDocument ChoiceField(string name, System.Collections.Generic.IEnumerable<string> options, string? value = null, double? width = null, double height = 22, OfficeAlignment alignment = OfficeAlignment.Start, double fontSize = 10, double spacingBefore = 0, double spacingAfter = 6, bool isComboBox = true, PdfFormFieldStyle? style = null) {
        AddBlock(new ChoiceFieldBlock(name, options, value, width, height, Directed(alignment), fontSize, spacingBefore, spacingAfter, isComboBox, style));
        return this;
    }

    /// <summary>Adds a simple AcroForm multi-select choice field at the current flow position.</summary>
    internal PdfDocument MultiSelectChoiceField(string name, System.Collections.Generic.IEnumerable<string> options, System.Collections.Generic.IEnumerable<string>? values = null, double? width = null, double height = 72, OfficeAlignment alignment = OfficeAlignment.Start, double fontSize = 10, double spacingBefore = 0, double spacingAfter = 6, PdfFormFieldStyle? style = null) {
        AddBlock(new ChoiceFieldBlock(name, options, values, width, height, Directed(alignment), fontSize, spacingBefore, spacingAfter, isComboBox: false, allowsMultipleSelection: true, style));
        return this;
    }

    /// <summary>Adds a simple AcroForm radio button group at the current flow position.</summary>
    internal PdfDocument RadioButtonGroup(string name, System.Collections.Generic.IEnumerable<string> options, string? value = null, double size = 14, double gap = 6, OfficeAlignment alignment = OfficeAlignment.Start, double spacingBefore = 0, double spacingAfter = 6, PdfFormFieldStyle? style = null) {
        Guard.Positive(size, nameof(size));
        AddBlock(new RadioButtonGroupBlock(name, options, value, size, gap, Directed(alignment), spacingBefore, spacingAfter, style));
        return this;
    }
}
