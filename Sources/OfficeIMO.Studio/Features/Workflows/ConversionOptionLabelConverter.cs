using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.PowerPoint;
using System.Globalization;
using Avalonia.Data.Converters;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.IWork;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workflows;

/// <summary>Localized labels for the canonical conversion modes exposed by the workbench.</summary>
public sealed class ConversionOptionLabelConverter : IValueConverter {
    public object Convert(object? value, Type targetType, object? parameter, CultureInfo culture) {
        if (value is PdfEpubLayout epubLayout)
            return StudioLocalization.Current.GetOrDefault("Conversion.Epub.Layout." + epubLayout, epubLayout switch {
                PdfEpubLayout.Auto => "Automatic",
                PdfEpubLayout.Reflowable => "Reflowable text",
                PdfEpubLayout.FixedLayout => "Fixed page layout",
                _ => string.Empty
            });
        string label = value switch {
            IWorkConversionMode.Auto => "Editable content with preview fallback",
            IWorkConversionMode.EditableOnly => "Editable content only",
            IWorkConversionMode.VisualOnly => "Embedded visual preview",
            WordPdfImportMode.EditableContent or PowerPointPdfImportMode.EditableContent => "Editable content",
            WordPdfImportMode.VisualPages or PowerPointPdfImportMode.VisualPages => "Visual pages",
            PowerPointPdfImportMode.HybridVisualAndEditableTables => "Visual pages with editable tables",
            PowerPointPdfImportMode.EditableTables => "Editable tables only",
            ExcelPdfWorksheetLayoutMode.WorksheetCanvas => "Worksheet canvas",
            ExcelPdfWorksheetLayoutMode.FlowTable => "Flowing tables",
            PdfHtmlProfile.PositionedReview => "Positioned pages",
            PdfHtmlProfile.Semantic => "Semantic document",
            _ => string.Empty
        };
        return StudioLocalization.Current.GetOrDefault("Conversion.Mode." + value, label);
    }
    public object ConvertBack(object? value, Type targetType, object? parameter, CultureInfo culture) => throw new NotSupportedException();
}
