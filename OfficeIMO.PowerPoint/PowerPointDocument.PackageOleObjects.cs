using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private int _lastEmbeddedObjectNumber;

        internal string? TryAddPackageOlePart(string slide, string contentType, byte[] data) {
            if (EditablePackage is not { } package) return null;

            string folder = slide.Substring(0, slide.LastIndexOf('/') + 1);
            string stem = folder + "embeddings/embeddedObject";
            int number = _lastEmbeddedObjectNumber;
            string name;
            do {
                number++;
                name = stem + (number == 1 ? string.Empty : number.ToString(CultureInfo.InvariantCulture)) + ".bin";
            } while (package.PartExists(name));

            package.CreateBinaryPart(name, null, data);
            string? declared = package.GetContentType(name);
            if (declared == null) package.AddDefaultContentType("bin", contentType);
            else if (!string.Equals(declared, contentType, StringComparison.OrdinalIgnoreCase)) package.SetOverride(name, contentType);

            string id;
            try {
                id = package.AddRelationship(slide, EmbeddedObjectRelationshipType, name,
                    id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
            } catch {
                package.DeletePart(name);
                throw;
            }
            _lastEmbeddedObjectNumber = number;
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return id;
        }

        internal string? TryAddPackageOleLink(string slide, Uri target) {
            if (EditablePackage is not { } package) return null;
            long next = 1;
            string id = ReserveSlideRelationshipId(ReadPackageRelationshipIds(package.GetRelationships(slide)), ref next);
            package.AddRelationship(slide, EmbeddedObjectRelationshipType, target.OriginalString, external: true, id: id);
            InvalidatePackageRelationships();
            MarkPackageEdited();
            return id;
        }
    }
}
