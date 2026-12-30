using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.Reader.PowerPoint;

internal static class PowerPointReaderImageAssets {
    internal static ReaderImageAssets Collect(PowerPointDocument deck, string sourceName,
        ReaderOptions options, ReaderPowerPointOptions powerPointOptions, CancellationToken cancellationToken) {
        var images = new ReaderImageAssets(sourceName, ReaderInputKind.PowerPoint, options);
        // Layouts and masters are shared, so their placements are found once for all slides.
        var shown = new Dictionary<PowerPointPartRef, Dictionary<string, List<(string? Alt, string? Title, bool Hidden, OfficeXmlNode Crop)>>>();
        IReadOnlyList<PowerPointSlide> slides = deck.Slides;
        for (int index = 0; index < slides.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!powerPointOptions.IncludeHiddenSlides && slides[index].Hidden) continue;
            foreach (var (owner, relationshipId, image) in PowerPointImageAssets.Enumerate(
                slides[index].PartRef, powerPointOptions.IncludeSpeakerNotes, cancellationToken)) {
                if (!shown.TryGetValue(owner, out var byRelationship)) shown.Add(owner, byRelationship = PowerPointImageAssets.Placements(owner));
                var placements = byRelationship.TryGetValue(relationshipId, out var found) ? new(found)
                    : new List<(string? Alt, string? Title, bool Hidden, OfficeXmlNode Crop)> { default };
                images.TrimPlacements(placements);
                foreach (var (alt, title, hidden, crop) in placements) {
                    if (hidden && !powerPointOptions.IncludeHiddenShapes) continue;
                    images.Add(new Uri(image.Name, UriKind.Relative), image.ContentType, relationshipId,
                        () => image.OpenContentStream(cancellationToken), alt, title,
                        ReaderRecognitionImage.ReadCrop(crop.Attribute("l"), crop.Attribute("t"), crop.Attribute("r"), crop.Attribute("b")),
                        slideNumber: index + 1);
                }
            }
            shown.Remove(slides[index].PartRef);
        }
        return images;
    }
}
