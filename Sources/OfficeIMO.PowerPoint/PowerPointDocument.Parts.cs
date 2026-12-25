using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>Finds the internal target of a package-level relationship.</summary>
        internal OpenXml.PowerPointPartRef RootRelatedPart(string relationshipType) {
            return ReadablePackage is { } package && FirstRelated(package, null, relationshipType, out _) is { } name
                ? OpenXml.PowerPointPartRef.Package(this, name)
                : default;
        }

        private const int MaxPartCloneDepth = 128;

        // The next id the part has no relationship with yet, searched on from the last one given out.
        private static string NextFreeRelationshipId(OfficeOpcEditablePackage package, string source, ref long nextId) {
            string id;
            do {
                id = "rId" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
            } while (package.HasRelationshipId(source, id));
            return id;
        }

        private static string ReserveSlideRelationshipId(HashSet<string> existingRelationships, ref long nextId) {
            string slideRelId;
            do {
                slideRelId = "rId" + nextId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                nextId = checked(nextId + 1);
            } while (!existingRelationships.Add(slideRelId));

            return slideRelId;
        }
    }
}
