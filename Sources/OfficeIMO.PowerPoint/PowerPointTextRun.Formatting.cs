namespace OfficeIMO.PowerPoint {
    public partial class PowerPointTextRun {
        /// <summary>Sets <see cref="Bold"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetBold(bool isBold = true) {
            Bold = isBold;
            return this;
        }

        /// <summary>Sets <see cref="Italic"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetItalic(bool isItalic = true) {
            Italic = isItalic;
            return this;
        }

        /// <summary>Sets <see cref="Underline"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetUnderline(bool underline = true) {
            Underline = underline;
            return this;
        }

        /// <summary>Sets <see cref="Strikethrough"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetStrikethrough(bool strikethrough = true) {
            Strikethrough = strikethrough;
            return this;
        }

        /// <summary>Sets <see cref="FontSize"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetFontSize(global::OfficeIMO.OfficeLength size) {
            FontSize = size;
            return this;
        }

        /// <summary>Sets <see cref="FontFamily"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetFontFamily(string fontFamily) {
            FontFamily = fontFamily;
            return this;
        }

        /// <summary>Sets <see cref="Color"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetColor(global::OfficeIMO.OfficeColor color) {
            Color = color;
            return this;
        }

        /// <summary>Sets <see cref="BackgroundColor"/> and returns this run.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal PowerPointTextRun SetBackgroundColor(global::OfficeIMO.OfficeColor color) {
            BackgroundColor = color;
            return this;
        }
    }
}
