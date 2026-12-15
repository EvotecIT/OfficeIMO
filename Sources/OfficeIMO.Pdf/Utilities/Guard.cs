using System.Runtime.CompilerServices;

namespace OfficeIMO.Pdf;

internal static class Guard {
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void NotNull<T>(T? value, string paramName) where T : class {
        if (value is null) throw new System.ArgumentNullException(paramName, $"Parameter '{paramName}' cannot be null.");
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void NotNullOrWhiteSpace(string? value, string paramName) {
        if (value is null)
            throw new System.ArgumentNullException(paramName, $"Parameter '{paramName}' cannot be null.");

        if (string.IsNullOrWhiteSpace(value))
            throw new System.ArgumentException($"Parameter '{paramName}' cannot be empty or whitespace.", paramName);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void AbsoluteUri(string? value, string paramName) {
        NotNullOrWhiteSpace(value, paramName);
        if (!System.Uri.TryCreate(value, System.UriKind.Absolute, out _))
            throw new System.ArgumentException($"Parameter '{paramName}' must be an absolute URI.", paramName);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void OptionalAbsoluteUri(string? value, string paramName) {
        if (value is null)
            return;

        AbsoluteUri(value, paramName);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void UriAction(string? value, string paramName) {
        NotNullOrWhiteSpace(value, paramName);
        if (!IsUriAction(value)) {
            throw new System.ArgumentException($"Parameter '{paramName}' must be an absolute URI or a relative URI action target.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void OptionalUriAction(string? value, string paramName) {
        if (value is null)
            return;

        UriAction(value, paramName);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool IsUriAction(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        string uriAction = value!;
        for (int i = 0; i < uriAction.Length; i++) {
            if (char.IsControl(uriAction[i])) {
                return false;
            }
        }

        return System.Uri.TryCreate(uriAction, System.UriKind.RelativeOrAbsolute, out _);
    }

    internal static bool IsUriAction(string? value, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        // Uri.TryCreate cannot be interrupted while parsing. Keep that final call bounded.
        const int maximumUriLength = 65_519;
        if (value is null || value.Length > maximumUriLength || IsNullOrWhiteSpaceCancellable(value, cancellationToken)) return false;
        for (int index = 0; index < value.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (char.IsControl(value[index])) return false;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return System.Uri.TryCreate(value, System.UriKind.RelativeOrAbsolute, out _);
    }

    internal static bool IsNullOrWhiteSpaceCancellable(string? value, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (value is null) return true;
        for (int index = 0; index < value.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!char.IsWhiteSpace(value[index])) return false;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return true;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void NotNullOrEmpty(byte[]? value, string paramName) {
        if (value is null)
            throw new System.ArgumentNullException(paramName, $"Parameter '{paramName}' cannot be null.");

        if (value.Length == 0)
            throw new System.ArgumentException($"Parameter '{paramName}' cannot be empty.", paramName);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void Positive(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0)
            throw new System.ArgumentOutOfRangeException(paramName, value, $"Parameter '{paramName}' must be a finite positive number.");
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void NonNegative(double value, string paramName) {
        if (double.IsNaN(value) || double.IsInfinity(value) || value < 0)
            throw new System.ArgumentOutOfRangeException(paramName, value, $"Parameter '{paramName}' must be a finite non-negative number.");
    }

    public static void NonNegativeInsets(OfficeInsets value, string paramName) {
        NonNegative(value.Left.ToPoints(), paramName + ".Left");
        NonNegative(value.Top.ToPoints(), paramName + ".Top");
        NonNegative(value.Right.ToPoints(), paramName + ".Right");
        NonNegative(value.Bottom.ToPoints(), paramName + ".Bottom");
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void PositiveInteger(int value, string paramName) {
        if (value < 1) {
            throw new System.ArgumentOutOfRangeException(paramName, value, $"Parameter '{paramName}' must be a positive integer.");
        }
    }

    // PDF authoring lays lines out left to right, so logical Start and End resolve to Left and Right.
    private static OfficeAlignment ResolveLogicalAlign(OfficeAlignment value) =>
        value == OfficeAlignment.Start ? OfficeAlignment.Left : value == OfficeAlignment.End ? OfficeAlignment.Right : value;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static OfficeAlignment LeftCenterRightAlign(OfficeAlignment value, string paramName, string context) {
        OfficeAlignment resolved = ResolveLogicalAlign(value);
        if (resolved != OfficeAlignment.Left && resolved != OfficeAlignment.Center && resolved != OfficeAlignment.Right) {
            throw new System.ArgumentException($"{context} alignment must be Left, Center, Right, Start, or End.", paramName);
        }
        return resolved;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static OfficeAlignment ParagraphAlign(OfficeAlignment value, string paramName, string context) {
        OfficeAlignment resolved = ResolveLogicalAlign(value);
        if (resolved != OfficeAlignment.Left && resolved != OfficeAlignment.Center && resolved != OfficeAlignment.Right && resolved != OfficeAlignment.Justify) {
            throw new System.ArgumentException($"{context} alignment must be Left, Center, Right, Justify, Start, or End.", paramName);
        }
        return resolved;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static OfficeAlignment TableColumnAlign(OfficeAlignment value, string paramName) {
        OfficeAlignment resolved = ResolveLogicalAlign(value);
        if (resolved != OfficeAlignment.Left && resolved != OfficeAlignment.Center && resolved != OfficeAlignment.Right) {
            throw new System.ArgumentException("Table column alignments must be Left, Center, Right, Start, or End.", paramName);
        }
        return resolved;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void TableCellVerticalAlign(OfficeTextVerticalAlignment value, string paramName) {
        if (value != OfficeTextVerticalAlignment.Top && value != OfficeTextVerticalAlignment.Center && value != OfficeTextVerticalAlignment.Bottom) {
            throw new System.ArgumentException("Table vertical alignments must be defined PDF cell vertical alignment values.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void PageOrientation(OfficePageOrientation value, string paramName) {
        if (value != OfficePageOrientation.Portrait && value != OfficePageOrientation.Landscape) {
            throw new System.ArgumentException("PDF page orientation must be Portrait or Landscape.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void PageNumberStyle(PdfPageNumberStyle value, string paramName) {
        if (value != PdfPageNumberStyle.Arabic &&
            value != PdfPageNumberStyle.LowerRoman &&
            value != PdfPageNumberStyle.UpperRoman &&
            value != PdfPageNumberStyle.LowerLetter &&
            value != PdfPageNumberStyle.UpperLetter) {
            throw new System.ArgumentException("PDF page number style must be Arabic, LowerRoman, UpperRoman, LowerLetter, or UpperLetter.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void CatalogPageMode(PdfCatalogPageMode value, string paramName) {
        if (value != PdfCatalogPageMode.UseNone &&
            value != PdfCatalogPageMode.UseOutlines &&
            value != PdfCatalogPageMode.UseThumbs &&
            value != PdfCatalogPageMode.FullScreen &&
            value != PdfCatalogPageMode.UseOC &&
            value != PdfCatalogPageMode.UseAttachments) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF catalog page mode must be UseNone, UseOutlines, UseThumbs, FullScreen, UseOC, or UseAttachments.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void CatalogPageLayout(PdfCatalogPageLayout value, string paramName) {
        if (value != PdfCatalogPageLayout.SinglePage &&
            value != PdfCatalogPageLayout.OneColumn &&
            value != PdfCatalogPageLayout.TwoColumnLeft &&
            value != PdfCatalogPageLayout.TwoColumnRight &&
            value != PdfCatalogPageLayout.TwoPageLeft &&
            value != PdfCatalogPageLayout.TwoPageRight) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF catalog page layout must be SinglePage, OneColumn, TwoColumnLeft, TwoColumnRight, TwoPageLeft, or TwoPageRight.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void NonFullScreenPageMode(PdfNonFullScreenPageMode value, string paramName) {
        if (value != PdfNonFullScreenPageMode.UseNone &&
            value != PdfNonFullScreenPageMode.UseOutlines &&
            value != PdfNonFullScreenPageMode.UseThumbs &&
            value != PdfNonFullScreenPageMode.UseOC) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF non-full-screen page mode must be UseNone, UseOutlines, UseThumbs, or UseOC.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void ViewerDirection(PdfViewerDirection value, string paramName) {
        if (value != PdfViewerDirection.LeftToRight &&
            value != PdfViewerDirection.RightToLeft) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF viewer direction must be LeftToRight or RightToLeft.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void PrintScaling(PdfPrintScaling value, string paramName) {
        if (value != PdfPrintScaling.AppDefault &&
            value != PdfPrintScaling.None) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF print scaling must be AppDefault or None.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void DuplexMode(PdfDuplexMode value, string paramName) {
        if (value != PdfDuplexMode.Simplex &&
            value != PdfDuplexMode.DuplexFlipShortEdge &&
            value != PdfDuplexMode.DuplexFlipLongEdge) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF duplex mode must be Simplex, DuplexFlipShortEdge, or DuplexFlipLongEdge.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void FormFieldTextAlignment(PdfFormFieldTextAlignment value, string paramName) {
        if (value != PdfFormFieldTextAlignment.Left &&
            value != PdfFormFieldTextAlignment.Center &&
            value != PdfFormFieldTextAlignment.Right) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF form field text alignment must be Left, Center, or Right.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void PageBoundaryBox(PdfPageBoundaryBox value, string paramName) {
        if (value != PdfPageBoundaryBox.MediaBox &&
            value != PdfPageBoundaryBox.CropBox &&
            value != PdfPageBoundaryBox.BleedBox &&
            value != PdfPageBoundaryBox.TrimBox &&
            value != PdfPageBoundaryBox.ArtBox) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF page boundary box must be MediaBox, CropBox, BleedBox, TrimBox, or ArtBox.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void ComplianceProfile(PdfComplianceProfile value, string paramName) {
        if (value != PdfComplianceProfile.None &&
            value != PdfComplianceProfile.PdfA2B &&
            value != PdfComplianceProfile.PdfA2U &&
            value != PdfComplianceProfile.PdfA2A &&
            value != PdfComplianceProfile.PdfA3B &&
            value != PdfComplianceProfile.PdfA3U &&
            value != PdfComplianceProfile.PdfA3A &&
            value != PdfComplianceProfile.PdfA4 &&
            value != PdfComplianceProfile.PdfA4E &&
            value != PdfComplianceProfile.PdfA4F &&
            value != PdfComplianceProfile.PdfUa1 &&
            value != PdfComplianceProfile.PdfUa2 &&
            value != PdfComplianceProfile.FacturX &&
            value != PdfComplianceProfile.Zugferd &&
            value != PdfComplianceProfile.PdfX1A2003 &&
            value != PdfComplianceProfile.PdfX4) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF compliance profile must be None, PdfA2B, PdfA2U, PdfA2A, PdfA3B, PdfA3U, PdfA3A, PdfA4, PdfA4E, PdfA4F, PdfUa1, PdfUa2, FacturX, Zugferd, PdfX1A2003, or PdfX4.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void FileVersion(PdfFileVersion value, string paramName) {
        if (value != PdfFileVersion.Pdf14 &&
            value != PdfFileVersion.Pdf15 &&
            value != PdfFileVersion.Pdf16 &&
            value != PdfFileVersion.Pdf17 &&
            value != PdfFileVersion.Pdf20) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF file version must be Pdf14, Pdf15, Pdf16, Pdf17, or Pdf20.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void OutputIntentPolicy(PdfOutputIntentPolicy value, string paramName) {
        if (value != PdfOutputIntentPolicy.Unspecified &&
            value != PdfOutputIntentPolicy.SrgbIec6196621 &&
            value != PdfOutputIntentPolicy.PdfXPrintCondition) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF output-intent policy must be Unspecified, SrgbIec6196621, or PdfXPrintCondition.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void OutputIntentSubtype(PdfOutputIntentSubtype value, string paramName) {
        if (value != PdfOutputIntentSubtype.GtsPdfA1 &&
            value != PdfOutputIntentSubtype.GtsPdfX) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF output-intent subtype must be GtsPdfA1 or GtsPdfX.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void TrappingStatus(PdfTrappingStatus value, string paramName) {
        if (value != PdfTrappingStatus.Unknown &&
            value != PdfTrappingStatus.False &&
            value != PdfTrappingStatus.True) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF trapping status must be Unknown, False, or True.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void BlackPreservationMode(PdfBlackPreservationMode value, string paramName) {
        if (value != PdfBlackPreservationMode.None &&
            value != PdfBlackPreservationMode.PureBlack &&
            value != PdfBlackPreservationMode.NeutralAxis) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF black-preservation mode must be None, PureBlack, or NeutralAxis.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void TaggedStructureMode(PdfTaggedStructureMode value, string paramName) {
        if (value != PdfTaggedStructureMode.None &&
            value != PdfTaggedStructureMode.CatalogMarkers) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF tagged-structure mode must be None or CatalogMarkers.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void AssociatedFileRelationship(PdfAssociatedFileRelationship value, string paramName) {
        if (value != PdfAssociatedFileRelationship.Unspecified &&
            value != PdfAssociatedFileRelationship.Source &&
            value != PdfAssociatedFileRelationship.Data &&
            value != PdfAssociatedFileRelationship.Alternative &&
            value != PdfAssociatedFileRelationship.Supplement &&
            value != PdfAssociatedFileRelationship.C2paManifest) {
            throw new System.ArgumentOutOfRangeException(paramName, "PDF associated-file relationship must be Unspecified, Source, Data, Alternative, Supplement, or C2paManifest.");
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void TextBaseline(OfficeTextBaseline value, string paramName) {
        if (value != OfficeTextBaseline.Normal &&
            value != OfficeTextBaseline.Superscript &&
            value != OfficeTextBaseline.Subscript) {
            throw new System.ArgumentException("PDF text baseline must be Normal, Superscript, or Subscript.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void TabLeaderStyle(PdfTabLeaderStyle value, string paramName) {
        if (value != PdfTabLeaderStyle.None &&
            value != PdfTabLeaderStyle.Dots &&
            value != PdfTabLeaderStyle.Hyphens &&
            value != PdfTabLeaderStyle.Underscores) {
            throw new System.ArgumentException("PDF tab leader style must be None, Dots, Hyphens, or Underscores.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void TabAlignment(PdfTabAlignment value, string paramName) {
        if (value != PdfTabAlignment.Left &&
            value != PdfTabAlignment.Center &&
            value != PdfTabAlignment.Right &&
            value != PdfTabAlignment.DecimalSeparator) {
            throw new System.ArgumentException("PDF tab alignment must be Left, Center, Right, or DecimalSeparator.", paramName);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void StandardFont(PdfStandardFont value, string paramName, string message) {
        if (value != PdfStandardFont.Helvetica &&
            value != PdfStandardFont.HelveticaOblique &&
            value != PdfStandardFont.HelveticaBold &&
            value != PdfStandardFont.HelveticaBoldOblique &&
            value != PdfStandardFont.TimesRoman &&
            value != PdfStandardFont.TimesItalic &&
            value != PdfStandardFont.TimesBold &&
            value != PdfStandardFont.TimesBoldItalic &&
            value != PdfStandardFont.Courier &&
            value != PdfStandardFont.CourierOblique &&
            value != PdfStandardFont.CourierBold &&
            value != PdfStandardFont.CourierBoldOblique) {
            throw new System.ArgumentOutOfRangeException(paramName, message);
        }
    }
}
