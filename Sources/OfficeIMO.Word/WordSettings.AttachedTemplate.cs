using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordSettings {
        private const string AttachedTemplateRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "attachedTemplate";
        private const string FileUriPrefix = "file:///";

        /// <summary>
        /// The template attached to the document, such as <c>C:\Templates\Report.dotx</c> or a URL, or null for none.
        /// Word uses its styles and building blocks, and with <see cref="LinkStyles"/> updates the document's styles from it.
        /// </summary>
        public string? AttachedTemplate {
            get {
                if (_document._ownedModel is not { } model) return null;
                OfficeXmlNode template = ReadSetting("attachedTemplate");
                if (template.Attribute(OfficeXmlNamespaces.Relationships, "id") is not { } id || SettingsPartName(model) is not { } part) return null;
                OfficeOpcRelationship? relationship = model.Package.ReadRelationships(part).FirstOrDefault(candidate => candidate.Id == id);
                if (relationship == null) return null;
                string target = Uri.UnescapeDataString(relationship.Target);
                // Word writes a local path as a file URI with the path's own separators.
                if (target.StartsWith(FileUriPrefix, StringComparison.OrdinalIgnoreCase)) {
                    string path = target.Substring(FileUriPrefix.Length);
                    if (path.Length > 1 && path[1] == ':' || path.StartsWith("\\\\", StringComparison.Ordinal)) return path;
                    return "/" + path;
                }
                return target;
            }
            set {
                if (_document._ownedModel is not { } model) throw new ObjectDisposedException(nameof(WordDocument));
                OfficeXmlNode settings = _document.GetSettingsRoot(create: value != null);
                if (settings.IsNone) return;
                string? part = SettingsPartName(model) ?? throw new InvalidOperationException("The document has no settings part.");
                OfficeXmlNode existing = settings.WChild("attachedTemplate");
                if (existing.Exists) {
                    string? oldId = existing.Attribute(OfficeXmlNamespaces.Relationships, "id");
                    existing.Remove();
                    if (oldId != null) {
                        WordPartView.RemoveOwnedPartRelationships(model.Package, part, link => link.Attribute("Id") == oldId);
                    }
                }
                if (value != null) {
                    if (string.IsNullOrWhiteSpace(value)) throw new ArgumentException("Give a template path or URL, or null to detach the template.", nameof(value));
                    string target = Path.IsPathRooted(value) && !value.Contains("://") ? FileUriPrefix + value.TrimStart('/') : value;
                    string id = model.Package.AddRelationship(part, AttachedTemplateRelationshipType, target, external: true);
                    WordSettingsXml.EnsureChild(settings, "attachedTemplate", WordSettingsXml.SettingsOrder)
                        .SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                }
                MarkChanged();
            }
        }

        /// <summary>Whether Word updates the document's styles from the <see cref="AttachedTemplate"/> when it opens the document.</summary>
        public bool LinkStyles {
            get => IsSettingEnabled("linkStyles");
            set => SetSettingPresence("linkStyles", value);
        }

        private static string? SettingsPartName(WordPackageModel model) =>
            model.SettingsRoot(create: false) is { Tree: { } tree } ? model.Package.FindPartName(tree) : null;
    }
}
