using OfficeIMO.Pdf;

namespace OfficeIMO.Web.Converter.Models;

public enum PdfToolInputMode {
    Single,
    Pair,
    Multiple
}

public enum PdfToolKind {
    Inspect,
    Merge,
    Split,
    Extract,
    Delete,
    Reorder,
    Rotate,
    Optimize,
    Protect,
    Unlock,
    Redact,
    Compare,
    ExtractAssets,
    ImagesToPdf,
    PageNumbers,
    Watermark,
    Sign,
    FillForm
}

public sealed record PdfToolDefinition(
    string Id,
    PdfToolKind Kind,
    string Group,
    string Label,
    string ShortLabel,
    string Description,
    PdfToolInputMode InputMode,
    string ActionLabel,
    bool RequiresPageSelection = false,
    bool RequiresPagesPerDocument = false,
    bool RequiresRotation = false,
    bool RequiresOptimizationProfile = false,
    bool RequiresUserPassword = false,
    bool RequiresOwnerPassword = false,
    bool RequiresRedactionText = false,
    bool RequiresDestructiveConfirmation = false,
    bool AcceptsImages = false);

public sealed record PdfToolRequest(
    PdfToolDefinition Tool,
    IReadOnlyList<SelectedDocument> Files,
    string PageSelection,
    int PagesPerDocument,
    int RotationDegrees,
    PdfOptimizationProfile OptimizationProfile,
    string UserPassword,
    string OwnerPassword,
    string RedactionText,
    bool DestructiveActionConfirmed,
    bool PreserveImageFormat = false,
    PdfToolSettings? Settings = null);

public sealed record PdfToolMessage(string Title, string Message, string ToneClass);

public sealed record PdfFileMoveRequest(int Index, int Offset);

public sealed record PdfToolResult(
    BrowserConversionArtifact Artifact,
    BrowserConversionArtifact? Report,
    IReadOnlyList<PdfToolMessage> Messages,
    string Summary,
    int? PageCount,
    long SourceBytes,
    bool PreviewInBrowser,
    IReadOnlyDictionary<string, string>? Details = null);

/// <summary>Settings that belong to one tool only.</summary>
public abstract record PdfToolSettings;

/// <summary>Page for each image: a paper size, or the image's own size when <paramref name="Paper"/> is "image".</summary>
public sealed record PdfImagePageSettings(string Paper, string Margin) : PdfToolSettings;

/// <summary><paramref name="Pattern"/> holds {n} for the page number and {total} for the last number.</summary>
public sealed record PdfPageNumberSettings(string Position, string Pattern, int Start, bool SkipFirstPage, int FontSize) : PdfToolSettings;

/// <summary>Words, or a picture when <paramref name="Picture"/> is set. Opacity is a percentage.</summary>
public sealed record PdfWatermarkSettings(string Text, byte[]? Picture, string Direction, string Size, string Color, int Opacity, bool BehindContent, string PageSelection) : PdfToolSettings;

/// <summary>A signature picture and the places it goes.</summary>
public sealed record PdfSignatureSettings(byte[] Picture, IReadOnlyList<PdfPagePlacement> Placements) : PdfToolSettings;

/// <summary>A box on the page as it is displayed. Position and size are fractions of the page width and height, from the top left.</summary>
public sealed record PdfPagePlacement(int Page, double X, double Y, double Width, double Height);

public sealed record PdfFormFillSettings(IReadOnlyDictionary<string, string[]> Values, bool Flatten) : PdfToolSettings;

/// <summary>The fields of a form with their places on the displayed pages.</summary>
public sealed record PdfFormView(IReadOnlyList<PdfFormFieldView> Fields, int PageCount, bool HasXfa, bool IsSigned);

public sealed record PdfFormFieldView(
    string Name,
    string Label,
    string Kind,
    IReadOnlyList<string> Values,
    IReadOnlyList<PdfFormOptionView> Options,
    bool ReadOnly,
    bool Required,
    bool Multiline,
    bool Password,
    int? MaxLength,
    bool Multiple,
    bool Editable,
    IReadOnlyList<PdfFormWidgetView> Widgets);

public sealed record PdfFormOptionView(string Value, string Text);

/// <summary>One place a field appears. <paramref name="On"/> is the value a check box or radio button stands for.</summary>
public sealed record PdfFormWidgetView(PdfPagePlacement Place, string? On);
