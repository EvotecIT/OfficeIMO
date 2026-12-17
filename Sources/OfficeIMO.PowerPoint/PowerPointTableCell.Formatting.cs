namespace OfficeIMO.PowerPoint;

public partial class PowerPointTableCell {
    /// <summary>Sets <see cref="Bold"/> for the entire cell and returns this instance.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal PowerPointTableCell SetBold(bool value = true) {
        Bold = value;
        return this;
    }

    /// <summary>Sets <see cref="Italic"/> for the entire cell and returns this instance.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal PowerPointTableCell SetItalic(bool value = true) {
        Italic = value;
        return this;
    }

    /// <summary>Sets <see cref="FontSize"/> for the entire cell and returns this instance.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal PowerPointTableCell SetFontSize(OfficeLength? fontSize) {
        FontSize = fontSize;
        return this;
    }

    /// <summary>Sets <see cref="FontFamily"/> for the entire cell and returns this instance.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal PowerPointTableCell SetFontFamily(string? fontFamily) {
        FontFamily = fontFamily;
        return this;
    }

    /// <summary>Sets <see cref="Color"/> for the entire cell and returns this instance.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal PowerPointTableCell SetColor(OfficeColor? color) {
        Color = color;
        return this;
    }

}
