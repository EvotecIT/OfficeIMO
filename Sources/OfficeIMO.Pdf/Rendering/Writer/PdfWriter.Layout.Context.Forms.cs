using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        // The width of a field without one at page level, and what it asks for where a column takes the size of its content.
        private const double DefaultFormFieldWidth = 180D;
        private bool fieldsFillIsolatedFrame;

        /// <summary>
        /// Whether a field without a width fills the current frame: a text column, an element narrower than its surroundings, or
        /// content of its own inside a row column. Padding alone does not count, so a panel across the page keeps the default width.
        /// </summary>
        private bool FieldsFillFrame => activeColumnFlow != null || fieldsFillIsolatedFrame ||
            activeContainerScopes.Exists(static scope => scope.Style.MaxWidth?.ToPoints() is double limit && scope.OuterWidth >= limit - .001D &&
                limit < scope.ParentOptions.PageWidth.ToPoints() - scope.ParentOptions.MarginLeft.ToPoints() - scope.ParentOptions.MarginRight.ToPoints() - .001D);

        private void RenderFormFieldBlock(FormFieldBlock block, double containerX, double containerWidth) {
            double frameMarginLeft = currentOpts.MarginLeft.ToPoints();
            double spacingBefore = PlaceFixedFlowBlock(block.DisplayName, GetFormFieldFixedWidth(block), block.Height,
                block.SpacingBefore, block.SpacingAfter, ref containerWidth);

            if (spacingBefore > 0) {
                y -= spacingBefore;
            }

            double width = GetFormFieldWidth(block, FieldsFillFrame ? containerWidth : Math.Min(containerWidth, DefaultFormFieldWidth));
            double x = GetAlignedObjectX(containerX + currentOpts.MarginLeft.ToPoints() - frameMarginLeft, containerWidth, width, block.Alignment);
            AddFormFieldAnnotation(block, x, y, width);
            pageDirty = true;
            y -= block.Height + block.SpacingAfter;
        }

        /// <summary>The width a field needs, or zero for a field without a width of its own.</summary>
        private double GetFormFieldFixedWidth(FormFieldBlock block) =>
            block is RadioButtonGroupBlock radioButtonGroup ? GetRadioButtonGroupWidth(radioButtonGroup) : block.Width ?? 0D;

        private double GetFormFieldWidth(FormFieldBlock block, double defaultWidth) =>
            block.Width.HasValue ? GetFormFieldFixedWidth(block) : defaultWidth;

        private void AddFormFieldAnnotation(FormFieldBlock block, double x, double topY, double width) {
            var field = new FormFieldAnnotation {
                X1 = x,
                Y1 = topY - block.Height,
                X2 = x + width,
                Y2 = topY,
                Name = block.Name,
                Style = block.Style
            };
            switch (block) {
                case TextFieldBlock text:
                    field.Kind = FormFieldAnnotationKind.Text;
                    field.Value = text.Value;
                    field.FontSize = text.FontSize;
                    break;
                case SignatureFieldBlock:
                    field.Kind = FormFieldAnnotationKind.Signature;
                    break;
                case CheckBoxBlock checkBox:
                    field.Kind = FormFieldAnnotationKind.CheckBox;
                    field.Value = checkBox.IsChecked ? checkBox.CheckedValueName : "Off";
                    field.IsChecked = checkBox.IsChecked;
                    field.CheckedValueName = checkBox.CheckedValueName;
                    break;
                case RadioButtonGroupBlock radioButtons:
                    field.Kind = FormFieldAnnotationKind.RadioButtonGroup;
                    // The labels beside the buttons are page text, not part of the field.
                    field.X2 = x + radioButtons.Size;
                    field.Value = radioButtons.Value;
                    field.Options = radioButtons.Options;
                    field.ButtonSize = radioButtons.Size;
                    field.ButtonGap = radioButtons.Gap;
                    break;
                case ChoiceFieldBlock choice:
                    field.Kind = FormFieldAnnotationKind.Choice;
                    field.Value = choice.Value;
                    field.Values = choice.Values;
                    field.FontSize = choice.FontSize;
                    field.Options = choice.Options;
                    field.IsComboBox = choice.IsComboBox;
                    field.AllowsMultipleSelection = choice.AllowsMultipleSelection;
                    break;
                default:
                    throw new NotSupportedException("Unknown form field block: " + block.GetType().Name);
            }
            AddFormFieldAnnotation(field);
            if (block is RadioButtonGroupBlock group) RenderRadioButtonLabels(group, x, topY);
        }

        private double GetRadioButtonGroupLabelFontSize(RadioButtonGroupBlock block) =>
            PdfRadioButtonLayout.GetLabelFontSize(currentOpts.DefaultFontSize.ToPoints(), block.Size);

        private static double GetRadioButtonGroupLabelGap(RadioButtonGroupBlock block) =>
            PdfRadioButtonLayout.GetLabelGap(block.Size);

        private double GetRadioButtonGroupWidth(RadioButtonGroupBlock block) {
            PdfStandardFont font = ChooseNormal(currentOpts.DefaultFont);
            double fontSize = GetRadioButtonGroupLabelFontSize(block);
            double labelWidth = block.Options.Max(option => EstimateSimpleTextWidthForOptions(option, font, fontSize, currentOpts));
            return block.Size + GetRadioButtonGroupLabelGap(block) + labelWidth;
        }

        private void RenderRadioButtonLabels(RadioButtonGroupBlock block, double x, double topY) {
            PdfStandardFont font = ChooseNormal(currentOpts.DefaultFont);
            string fontResource = GetStandardFontResourceName(font, font);
            double fontSize = GetRadioButtonGroupLabelFontSize(block);
            double labelX = x + block.Size + GetRadioButtonGroupLabelGap(block);
            double ascender = GetAscenderForOptions(font, fontSize, currentOpts);
            double descender = GetDescenderForOptions(font, fontSize, currentOpts);
            double labelBaselineOffset = (block.Size - ascender - descender) / 2D + descender;

            for (int i = 0; i < block.Options.Count; i++) {
                double optionTop = topY - i * (block.Size + block.Gap);
                double baseline = optionTop - block.Size + labelBaselineOffset;
                AppendPageText(sb, block.Options[i], font, fontResource, fontSize, block.Style.TextColor, labelX, baseline, currentOpts);
            }
        }

    }
}
