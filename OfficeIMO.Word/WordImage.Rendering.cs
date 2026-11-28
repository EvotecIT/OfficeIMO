using OfficeIMO.Core.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordImage {
    // Rendering prefers the vector resource, while the ordinary blip remains the raster fallback.
    internal IEnumerable<byte[]> GetRenderingImageCandidates(CancellationToken cancellationToken) {
        WordPartView? owner = GetContainingPart();
        if (GetSvgRelationshipId() is string svgId && owner?.GetPartById(svgId) is { } svg) {
            cancellationToken.ThrowIfCancellationRequested();
            using Stream stream = svg.OpenRead();
            yield return OfficeStreamReader.ReadAllBytes(stream, cancellationToken);
        }
        WordPartView? raster = RelationshipId is string id ? owner?.GetPartById(id) : null;
        using Stream fallback = raster?.OpenRead() ?? OpenRead();
        yield return OfficeStreamReader.ReadAllBytes(fallback, cancellationToken);
    }
}
