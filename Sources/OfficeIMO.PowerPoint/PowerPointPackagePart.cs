using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     One part of the presentation package: XML such as a slide or a custom XML part, or binary content such as an
    ///     image. Use it to read or change content the typed API doesn't model.
    /// </summary>
    /// <remarks>
    ///     Slides, shapes and other objects read before a part's content is replaced still show the old content; read them
    ///     again from the presentation. Relationship parts (<c>.rels</c>) and the content-types catalog aren't parts here:
    ///     change relationships through <see cref="AddRelationship"/>, <see cref="AddExternalRelationship"/> and
    ///     <see cref="RemoveRelationship"/>.
    /// </remarks>
    public sealed class PowerPointPackagePart {
        private readonly PowerPointDocument _document;

        internal PowerPointPackagePart(PowerPointDocument document, string name) {
            _document = document;
            Name = name;
        }

        internal PowerPointDocument Owner => _document;

        /// <summary>The part name, such as <c>/ppt/slides/slide1.xml</c>.</summary>
        public string Name { get; }

        /// <summary>The part's content type, or null when the package doesn't declare one.</summary>
        public string? ContentType => _document.RequireReadablePackage().GetContentType(Name);

        /// <summary>Whether the part holds XML, as its content type says.</summary>
        public bool IsXml => IsXmlContentType(ContentType);

        /// <summary>The part's relationships, in the order the package stores them.</summary>
        public IReadOnlyList<PowerPointPackageRelationship> Relationships => _document.ReadPackageRelationships(Name);

        /// <summary>The part's bytes as a save would write them now.</summary>
        public byte[] ToBytes() {
            OfficeOpcEditablePackage package = _document.RequireReadablePackage();
            RequireExists(package);
            return package.ReadPartBytesForSave(Name);
        }

        /// <summary>The part's XML as a save would write it now.</summary>
        /// <exception cref="InvalidOperationException">The part doesn't hold XML.</exception>
        /// <exception cref="OfficeIMO.OfficeLimitExceededException">The part has more characters than the load settings' <c>MaxCharactersInPart</c>.</exception>
        public string ReadXml() {
            if (!IsXml) throw new InvalidOperationException("The part '" + Name + "' doesn't hold XML.");
            byte[] bytes = ToBytes();
            using var reader = new StreamReader(new MemoryStream(bytes, writable: false), DeclaredEncoding(bytes), detectEncodingFromByteOrderMarks: true);
            long limit = _document.MaximumRawXmlCharacters;
            if (limit <= 0 || bytes.Length <= limit) return reader.ReadToEnd();
            // The load settings cap the characters a part may hold; the text is read only up to just past that cap.
            var text = new StringBuilder();
            char[] buffer = new char[4096];
            int read;
            while ((read = reader.Read(buffer, 0, buffer.Length)) > 0) {
                text.Append(buffer, 0, read);
                if (text.Length > limit) {
                    throw new InvalidDataException("The part '" + Name + "' has more than the " + limit + " characters the load settings allow.");
                }
            }
            return text.ToString();
        }

        /// <summary>Replaces the part's content. XML parts must receive well-formed XML.</summary>
        /// <exception cref="ArgumentException">The part holds XML and <paramref name="content"/> isn't well-formed XML.</exception>
        public void ReplaceBytes(byte[] content) {
            ArgumentNullException.ThrowIfNull(content);
            byte[] copy = (byte[])content.Clone();
            if (IsXml) EnsureWellFormed(copy, nameof(content));
            Replace(copy);
        }

        /// <summary>Replaces the part's XML, written as UTF-8; a declaration naming another encoding is changed to UTF-8.</summary>
        /// <exception cref="InvalidOperationException">The part doesn't hold XML.</exception>
        /// <exception cref="ArgumentException"><paramref name="xml"/> isn't well-formed XML.</exception>
        public void ReplaceXml(string xml) {
            ArgumentNullException.ThrowIfNull(xml);
            if (!IsXml) throw new InvalidOperationException("The part '" + Name + "' doesn't hold XML.");
            byte[] content = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(WithUtf8Declaration(xml));
            EnsureWellFormed(content, nameof(xml));
            Replace(content);
        }

        /// <summary>Adds a relationship from this part to <paramref name="target"/> and returns its id.</summary>
        public string AddRelationship(PowerPointPackagePart target, string relationshipType) {
            ArgumentNullException.ThrowIfNull(target);
            return _document.AddPackageRelationship(Name, target, relationshipType);
        }

        /// <summary>Adds an external relationship from this part, such as a hyperlink, and returns its id.</summary>
        public string AddExternalRelationship(Uri target, string relationshipType) =>
            _document.AddExternalPackageRelationship(Name, target, relationshipType);

        /// <summary>Removes the relationship with <paramref name="id"/>; the part it targets stays in the package.</summary>
        /// <returns>Whether the part had the relationship.</returns>
        public bool RemoveRelationship(string id) => _document.RemovePackageRelationship(Name, id);

        /// <inheritdoc />
        public override string ToString() => Name;

        internal static bool IsXmlContentType(string? contentType) =>
            contentType != null && (contentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase)
                || contentType.EndsWith("/xml", StringComparison.OrdinalIgnoreCase));

        // The text is written as UTF-8, so a declaration naming another encoding, as ReadXml returns it, says UTF-8 instead.
        private static string WithUtf8Declaration(string xml) {
            int start = xml.Length > 0 && xml[0] == '\uFEFF' ? 1 : 0;
            if (string.CompareOrdinal(xml, start, "<?xml", 0, 5) != 0) return xml;
            int end = xml.IndexOf("?>", start, StringComparison.Ordinal);
            if (end < 0) return xml;
            string declaration = xml.Substring(start, end - start);
            string updated = System.Text.RegularExpressions.Regex.Replace(declaration, "encoding\\s*=\\s*([\"'])[^\"']*\\1", "encoding=\"UTF-8\"");
            return updated == declaration ? xml : xml.Substring(0, start) + updated + xml.Substring(end);
        }

        // The encoding a byte order mark or the XML declaration names; UTF-8 when neither does.
        private static Encoding DeclaredEncoding(byte[] bytes) {
            try {
                using var reader = new XmlTextReader(new MemoryStream(bytes, writable: false)) { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
                reader.MoveToContent();
                return reader.Encoding ?? Encoding.UTF8;
            } catch (XmlException) {
                return Encoding.UTF8;
            }
        }

        internal static void EnsureWellFormed(byte[] content, string parameterName) {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            try {
                using XmlReader reader = XmlReader.Create(new MemoryStream(content, writable: false), settings);
                while (reader.Read()) { }
            } catch (XmlException exception) {
                throw new ArgumentException("The content isn't well-formed XML: " + exception.Message, parameterName, exception);
            }
        }

        private void Replace(byte[] content) {
            OfficeOpcEditablePackage package = _document.RequireEditablePackage();
            RequireExists(package);
            package.ReplacePart(Name, content, content.Length);
            _document.PackagePartReplaced();
        }

        private void RequireExists(OfficeOpcEditablePackage package) {
            if (!package.PartExists(Name)) throw new InvalidOperationException("The package no longer has the part '" + Name + "'.");
        }
    }

    /// <summary>A relationship from a package part, or from the package itself, to another part or an external target.</summary>
    public sealed class PowerPointPackageRelationship {
        internal PowerPointPackageRelationship(string id, string type, string target, bool isExternal, string? targetPartName) {
            Id = id;
            Type = type;
            Target = target;
            IsExternal = isExternal;
            TargetPartName = targetPartName;
        }

        /// <summary>The relationship id, such as <c>rId2</c>, that the source part's XML refers to.</summary>
        public string Id { get; }

        /// <summary>The relationship type URI.</summary>
        public string Type { get; }

        /// <summary>The target as written: a URI for an external relationship, a reference relative to the source otherwise.</summary>
        public string Target { get; }

        /// <summary>Whether the target is outside the package.</summary>
        public bool IsExternal { get; }

        /// <summary>The part name the target resolves to, or null for an external target.</summary>
        public string? TargetPartName { get; }
    }
}
