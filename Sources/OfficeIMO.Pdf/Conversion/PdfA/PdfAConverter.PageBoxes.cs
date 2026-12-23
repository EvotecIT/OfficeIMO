using System.Globalization;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    private const double MinimumBoxSide = 3D;
    private const double MaximumBoxSide = 14400D;

    /// <summary>
    /// PDF/A-2 and PDF/A-3 limit the sides of every page box to 3 to 14400 units. The page is drawn within the part of the
    /// CropBox inside the MediaBox, so boxes that reach further are cut to it and production boxes that viewers do not use go.
    /// </summary>
    private void RepairPageBoxes(PdfDictionary page, string location) {
        if (_part == 4) return;
        foreach (string key in new[] { "BleedBox", "TrimBox", "ArtBox" }) {
            if (ReadBox(page, key) is not null and var box && !IsAllowedBox(box) &&
                Change(PdfAConversionChangeKind.StructureUpdated, location, "Removed a " + key + " whose sides are beyond the PDF/A limits; it does not affect how the page is drawn.",
                    page, OfficeConversionLossKind.Omission)) {
                page.Items.Remove(key);
            }
        }
        double[]? media = ReadBox(page, "MediaBox");
        double[]? crop = ReadBox(page, "CropBox");
        if ((media is null || IsAllowedBox(media)) && (crop is null || IsAllowedBox(crop))) return;
        double[]? drawn = media is null ? crop : crop is null ? media : new[] {
            Math.Max(media[0], crop[0]), Math.Max(media[1], crop[1]), Math.Min(media[2], crop[2]), Math.Min(media[3], crop[3])
        };
        if (drawn is null || drawn[2] <= drawn[0] || drawn[3] <= drawn[1] || !IsAllowedBox(drawn)) {
            AddViolation(PdfAConversionRefusalReason.ImplementationLimitExceeded, location,
                "The page is drawn in an area whose sides are not all between " + MinimumBoxSide.ToString(CultureInfo.InvariantCulture) + " and " +
                MaximumBoxSide.ToString(CultureInfo.InvariantCulture) + " units, the PDF/A limits.", page);
            return;
        }
        if (!Change(PdfAConversionChangeKind.StructureUpdated, location, "Cut page boxes whose sides are beyond the PDF/A limits to the area the page is drawn in.", page)) return;
        if (media is null || !IsAllowedBox(media)) page.Items["MediaBox"] = NumberArray(drawn);
        if (crop is not null) page.Items["CropBox"] = NumberArray(drawn);
    }

    private double[]? ReadBox(PdfDictionary page, string key) {
        PdfObject? value = page.Items.TryGetValue(key, out PdfObject? own) ? own : key is "MediaBox" or "CropBox" ? FindInherited(page, key) : null;
        if (Resolve(value) is not PdfArray { Items.Count: >= 4 } array) return null;
        var numbers = new double[4];
        for (int index = 0; index < numbers.Length; index++) {
            if (Resolve(array.Items[index]) is not PdfNumber number) return null;
            numbers[index] = number.Value;
        }
        return new[] { Math.Min(numbers[0], numbers[2]), Math.Min(numbers[1], numbers[3]), Math.Max(numbers[0], numbers[2]), Math.Max(numbers[1], numbers[3]) };
    }

    private static bool IsAllowedBox(double[] box) =>
        box[2] - box[0] is >= MinimumBoxSide and <= MaximumBoxSide && box[3] - box[1] is >= MinimumBoxSide and <= MaximumBoxSide;
}
