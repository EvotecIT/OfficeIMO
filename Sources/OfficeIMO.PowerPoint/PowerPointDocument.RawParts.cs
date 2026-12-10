using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     The parts of the presentation package, in package order, for content the typed API doesn't model.
        ///     Relationship parts and the content-types catalog aren't listed.
        /// </summary>
        public IReadOnlyList<PowerPointPackagePart> PackageParts {
            get {
                OfficeOpcEditablePackage package = RequireReadablePackage();
                var parts = new List<PowerPointPackagePart>();
                foreach (string name in package.PartNames) {
                    if (IsPackageInfrastructure(name)) continue;
                    parts.Add(new PowerPointPackagePart(this, name));
                }
                return parts;
            }
        }

        /// <summary>The relationships of the package itself, such as the one to the presentation part.</summary>
        public IReadOnlyList<PowerPointPackageRelationship> PackageRelationships => ReadPackageRelationships(null);

        /// <summary>The package part named <paramref name="partName"/>, such as <c>/ppt/presentation.xml</c>, or null.</summary>
        public PowerPointPackagePart? GetPackagePart(string partName) {
            ArgumentNullException.ThrowIfNull(partName);
            OfficeOpcEditablePackage package = RequireReadablePackage();
            if (IsPackageInfrastructure(partName) || !package.PartExists(partName)) return null;
            // The package matches names once unescaped, so the name it holds decides what the part is.
            string name = package.GetPartName(partName) ?? partName;
            return IsPackageInfrastructure(name) ? null : new PowerPointPackagePart(this, name);
        }

        /// <summary>
        ///     Adds a part to the package and a relationship to it from <paramref name="source"/>, or from the package when
        ///     <paramref name="source"/> is null.
        /// </summary>
        /// <param name="partName">The new part's name, starting with <c>/</c>, such as <c>/customXml/item5.xml</c>.</param>
        /// <param name="contentType">The part's content type.</param>
        /// <param name="content">The part's bytes; XML content types require well-formed XML.</param>
        /// <param name="relationshipType">The type of the relationship that links the part.</param>
        /// <param name="source">The part the relationship goes from, or null for a package relationship.</param>
        /// <returns>The added part. <see cref="PowerPointPackagePart.Relationships"/> of the source holds the new relationship.</returns>
        /// <exception cref="InvalidOperationException">The package already has a part with that name.</exception>
        public PowerPointPackagePart AddPackagePart(string partName, string contentType, byte[] content, string relationshipType,
            PowerPointPackagePart? source = null) {
            ArgumentNullException.ThrowIfNull(partName);
            ArgumentNullException.ThrowIfNull(content);
            if (string.IsNullOrWhiteSpace(contentType)) throw new ArgumentException("A content type is required.", nameof(contentType));
            if (string.IsNullOrWhiteSpace(relationshipType)) throw new ArgumentException("A relationship type is required.", nameof(relationshipType));
            // A relationship target can't carry an unescaped '#' or '?': readers take what follows as a fragment or query.
            if (!OfficeOpcPartNames.IsCanonicalPartPath(partName) || IsPackageInfrastructure(partName)
                || partName.IndexOfAny(UriDelimiters) >= 0) {
                throw new ArgumentException("'" + partName + "' isn't a valid part name.", nameof(partName));
            }
            if (source != null && !ReferenceEquals(GetOwner(source), this)) {
                throw new ArgumentException("The source part belongs to another presentation.", nameof(source));
            }
            if (PowerPointPackagePart.IsXmlContentType(contentType)) PowerPointPackagePart.EnsureWellFormed(content, nameof(content));
            OfficeOpcEditablePackage package = RequireEditablePackage();
            if (package.PartExists(partName)) throw new InvalidOperationException("The package already has the part '" + partName + "'.");
            if (source != null && !package.PartExists(source.Name)) throw new InvalidOperationException("The package no longer has the part '" + source.Name + "'.");
            package.CreateBinaryPart(partName, contentType, (byte[])content.Clone());
            var added = new PowerPointPackagePart(this, partName);
            AddPackageRelationship(source?.Name, added, relationshipType);
            return added;
        }

        internal OfficeOpcEditablePackage RequireReadablePackage() {
            ThrowIfDisposed();
            return ReadablePackage ?? throw new InvalidOperationException("The presentation package can't be read.");
        }

        internal OfficeOpcEditablePackage RequireEditablePackage() {
            ThrowIfDisposed();
            return EditablePackage ?? throw new InvalidOperationException("The presentation is read-only.");
        }

        internal IReadOnlyList<PowerPointPackageRelationship> ReadPackageRelationships(string? sourcePartName) {
            OfficeOpcEditablePackage package = RequireReadablePackage();
            var relationships = new List<PowerPointPackageRelationship>();
            foreach (OfficeOpcRelationship relationship in package.ReadRelationships(sourcePartName)) {
                relationships.Add(new PowerPointPackageRelationship(relationship.Id, relationship.Type, relationship.Target,
                    relationship.IsExternal, relationship.TargetPartName));
            }
            return relationships;
        }

        internal string AddPackageRelationship(string? sourcePartName, PowerPointPackagePart target, string relationshipType) {
            if (string.IsNullOrWhiteSpace(relationshipType)) throw new ArgumentException("A relationship type is required.", nameof(relationshipType));
            if (!ReferenceEquals(GetOwner(target), this)) throw new ArgumentException("The target part belongs to another presentation.", nameof(target));
            OfficeOpcEditablePackage package = RequireEditablePackage();
            if (!package.PartExists(target.Name)) throw new InvalidOperationException("The package no longer has the part '" + target.Name + "'.");
            string relationshipTarget = sourcePartName == null ? target.Name.Substring(1) : OfficeOpcPartNames.GetRelativeTarget(sourcePartName, target.Name);
            string id = package.AddRelationship(sourcePartName, relationshipType, relationshipTarget);
            PackageRelationshipsChanged();
            return id;
        }

        internal string AddExternalPackageRelationship(string sourcePartName, Uri target, string relationshipType) {
            ArgumentNullException.ThrowIfNull(target);
            if (string.IsNullOrWhiteSpace(relationshipType)) throw new ArgumentException("A relationship type is required.", nameof(relationshipType));
            OfficeOpcEditablePackage package = RequireEditablePackage();
            string id = package.AddRelationship(sourcePartName, relationshipType, target.OriginalString, external: true);
            PackageRelationshipsChanged();
            return id;
        }

        internal bool RemovePackageRelationship(string sourcePartName, string id) {
            ArgumentNullException.ThrowIfNull(id);
            OfficeOpcEditablePackage package = RequireEditablePackage();
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
            if (!package.PartExists(relationshipsPart)) return false;
            OfficeXmlTree tree = package.GetXml(relationshipsPart);
            for (int node = tree.FindChild(tree.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                node = tree.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (!string.Equals(tree.GetAttribute(node, OfficeXmlNamespaces.None, "Id"), id, StringComparison.Ordinal)) continue;
                tree.Remove(node);
                PackageRelationshipsChanged();
                return true;
            }
            return false;
        }

        // A part the model adds beside the slides, such as a font or the custom properties, leaves the slides as they are.
        internal void PackagePartAdded() {
            MarkPackageEdited();
            InvalidatePackageRelationships();
        }

        // A relationship edit leaves every part's content as it was, so slides and shapes a caller holds keep working; the
        // slide order and the relationships are read again.
        private void PackageRelationshipsChanged() {
            MarkPackageEdited();
            InvalidatePackageRelationships();
            PackageSlidesChanged();
            _packageImageParts = null;
        }

        // A raw edit can change anything the model read, so the slide list and its relationships are read again.
        internal void PackagePartReplaced() {
            MarkPackageEdited();
            InvalidatePackageRelationships();
            PackageSlidesChanged();
            _packageSlides = null;
            _packageImageParts = null;
        }

        private static readonly char[] UriDelimiters = { '#', '?' };

        // The longest XML text a raw part read returns, from the load settings; 0 means no limit.
        internal long MaximumRawXmlCharacters => _deferredPackageOptions?.MaxCharactersInPart ?? 0;

        private static PowerPointDocument GetOwner(PowerPointPackagePart part) => part.Owner;

        private static bool IsPackageInfrastructure(string partName) =>
            string.Equals(OfficeOpcPackage.GetPartIdentity(partName), OfficeOpcPackage.GetPartIdentity("/[Content_Types].xml"), StringComparison.Ordinal)
            || OfficeOpcPartNames.GetRelationshipSourceDirectory(partName) != null;
    }
}
