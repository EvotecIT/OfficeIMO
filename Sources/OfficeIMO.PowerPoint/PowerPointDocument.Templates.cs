using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>Controls which source slides remain in a presentation created from a template.</summary>
    public enum PowerPointTemplateSlideRetention {
        /// <summary>Keep every source slide.</summary>
        All,
        /// <summary>Remove every source slide while preserving masters, layouts, theme, and assets.</summary>
        None,
        /// <summary>Keep only zero-based indexes listed in <see cref="PowerPointCreateOptions.TemplateSlideIndexes"/>.</summary>
        Selected
    }

    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Loads the template of a new presentation, preserving its masters, layouts, theme, relationships, and assets
        ///     while applying the requested source-slide policy. A `.potx` becomes a presentation for a `.pptx` destination.
        /// </summary>
        private static PowerPointDocument LoadTemplate(PowerPointCreateOptions options, string? destination) {
            string source = options.Template!;
            ArgumentException.ThrowIfNullOrWhiteSpace(source);
            if (options.TemplateSlides is < PowerPointTemplateSlideRetention.All or > PowerPointTemplateSlideRetention.Selected)
                throw new ArgumentOutOfRangeException(nameof(options), options.TemplateSlides, "Choose a supported template slide policy.");
            bool convertsTemplate = string.Equals(Path.GetExtension(source), ".potx", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(Path.GetExtension(destination), ".pptx", StringComparison.OrdinalIgnoreCase);
            if (convertsTemplate && TryCreateOwnedTemplate(source, options, out byte[] converted)) {
                return Load(new MemoryStream(converted, writable: false));
            }

            PowerPointDocument presentation = convertsTemplate
                ? Load(new MemoryStream(ConvertTemplateToPresentation(source), writable: false))
                : Load(source);
            try {
                presentation.ApplyTemplateSlideRetention(options);
                return presentation;
            } catch {
                presentation._discardChangesOnDispose = true;
                presentation.Dispose();
                throw;
            }
        }

        private static bool TryCreateOwnedTemplate(string inputPath, PowerPointCreateOptions options, out byte[] converted) {
            converted = Array.Empty<byte>();
            try {
                using Stream source = File.OpenRead(inputPath);
                if (source.Length > PowerPointLoadOptions.DefaultMaxInputBytes) return false;
                using PowerPointDocument template = OpenPackage(source, filePath: null, associatedStream: null,
                    new PowerPointLoadOptions { PersistenceMode = OfficeDocumentPersistenceMode.Explicit });
                if (template._loadedDocumentType != PowerPointPackageType.Template ||
                    template._loadedPackage is not { HasDuplicateContentTypes: false } package ||
                    package.GetRelationships(null).Any(edge => edge.IsExternal) || template.EditablePackage is not { } editable ||
                    !CanProjectTemplateContentTypes(editable)) return false;
                int selectedCount = options.TemplateSlideIndexes.Count;
                bool clearsSlides = options.TemplateSlides == PowerPointTemplateSlideRetention.None ||
                    options.TemplateSlides == PowerPointTemplateSlideRetention.Selected && selectedCount == 0;
                bool removesSelection = options.TemplateSlides == PowerPointTemplateSlideRetention.Selected &&
                    selectedCount > 0 && selectedCount < template.Slides.Count;
                if (clearsSlides || removesSelection) {
                    if (package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType) is not { } main) return false;
                    // The old type change chooses the name before removing the slides.
                    _ = NextSubtypeMainPartName(editable, main, out bool collision);
                    if (collision || removesSelection && !CanSaveCurrentSubtype(editable, main, requireTransitionalTypes: true)) return false;
                }
                if (!template.ApplyTemplateSlideRetention(options, ownedOnly: true)) return false;
                if (!template.TryCreateOwnedPackageBytes(keepsSubtype: false, PresentationMainContentType,
                    preserveVbaProject: false, out converted, requireTransitionalTypes: true)) return false;
                if (converted.LongLength > PowerPointLoadOptions.DefaultMaxInputBytes) return false;
            } catch (Exception exception) when (exception is InvalidDataException or System.Xml.XmlException or FormatException or NotSupportedException or OverflowException) {
                return false;
            }
            return true;
        }

        private static bool CanProjectTemplateContentTypes(OfficeOpcEditablePackage package, bool allowUnboundOverrides = false) {
            const int ns = OfficeXmlNamespaces.ContentTypes;
            OfficeXmlTree types = package.ContentTypes;
            var root = new OfficeXmlNode(types, types.Root);
            if (!root.Is(ns, "Types") || root.HasAttributes || HasRelationshipText(root)) return false;
            var checkedTypes = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode entry in root.Children()) {
                bool byExtension = entry.Is(ns, "Default");
                if (!byExtension && !entry.Is(ns, "Override")) return false;
                string key = byExtension ? "Extension" : "PartName";
                string? name = types.GetAttribute(entry.Node, OfficeXmlNamespaces.None, key);
                string? mediaType = types.GetAttribute(entry.Node, OfficeXmlNamespaces.None, "ContentType");
                if (string.IsNullOrEmpty(name) || (!byExtension && !allowUnboundOverrides && !package.PartExists(name!)) || string.IsNullOrEmpty(mediaType) ||
                    entry.FirstChild.Exists || HasRelationshipText(entry)) return false;
                if (checkedTypes.Add(mediaType!) && new System.Net.Mime.ContentType(mediaType!).MediaType != mediaType) return false;
                foreach (OfficeXmlAttribute attribute in entry.Attributes()) {
                    if (attribute.NamespaceUri.Length != 0 || attribute.LocalName != key && attribute.LocalName != "ContentType") return false;
                }
            }
            return true;
        }

        /// <summary>Removes all slides while preserving reusable template masters, layouts, themes, and assets.</summary>
        public void ClearSlides() {
            ThrowIfDisposed();
            if (!TryClearPackageSlides()) {
                throw new InvalidDataException("The presentation relationships could not be resolved while clearing the slides.");
            }
        }

        /// <summary>Adds a slide using a layout selected from a template inventory.</summary>
        public PowerPointSlide AddSlide(PowerPointTemplateLayoutInfo layout) {
            ArgumentNullException.ThrowIfNull(layout);
            return AddSlide(layout.MasterIndex, layout.LayoutIndex);
        }

        private bool ApplyTemplateSlideRetention(PowerPointCreateOptions options, bool ownedOnly = false) {
            if (options.TemplateSlides == PowerPointTemplateSlideRetention.None) {
                return ClearTemplateSlides(ownedOnly);
            }

            if (options.TemplateSlides == PowerPointTemplateSlideRetention.Selected) {
                int originalCount = Slides.Count;
                foreach (int index in options.TemplateSlideIndexes) {
                    if (index < 0 || index >= originalCount) {
                        if (ownedOnly) return false;
                        throw new ArgumentOutOfRangeException(nameof(options.TemplateSlideIndexes),
                            "Selected source slide index " + index + " is outside the template slide range.");
                    }
                }

                if (options.TemplateSlideIndexes.Count == 0) {
                    return ClearTemplateSlides(ownedOnly);
                }

                for (int slideIndex = originalCount - 1; slideIndex >= 0; slideIndex--) {
                    if (options.TemplateSlideIndexes.Contains(slideIndex)) continue;
                    if (ownedOnly) {
                        if (!TryRemovePackageSlide(slideIndex)) return false;
                    } else {
                        RemoveSlide(slideIndex);
                    }
                }
            }

            if (options.HideTemplateSlides) {
                IReadOnlyList<PowerPointSlide>? slides = ownedOnly ? GetPackageSlides() : Slides;
                if (slides == null) return false;
                for (int slideIndex = 0; slideIndex < slides.Count; slideIndex++) {
                    PowerPointSlide slide = slides[slideIndex];
                    if (ownedOnly && (slide.PackageTree is not { } tree ||
                        !tree.IsElement(tree.Root, OfficeXmlNamespaces.PresentationML, "sld") ||
                        GetPackageSlideEntry(slide.PackagePartName!) == null)) return false;
                    slide.Hidden = true;
                }
            }
            return true;
        }

        private bool ClearTemplateSlides(bool ownedOnly) {
            if (ownedOnly) return TryClearPackageSlides(requireTransitionalTypes: true);
            ClearSlides();
            return true;
        }
    }

    public partial class PowerPointSlide {
        /// <summary>
        ///     Creates a slide textbox from an inventoried text placeholder while preserving semantic type,
        ///     placeholder index, authored name, and bounds.
        /// </summary>
        public PowerPointTextBox AddTextToPlaceholder(PowerPointTemplatePlaceholderInfo placeholder, string text) {
            ArgumentNullException.ThrowIfNull(placeholder);
            if (!placeholder.Bounds.HasValue) {
                throw new InvalidOperationException("Template placeholder '" + placeholder.Name +
                    "' does not define usable bounds.");
            }
            if (placeholder.Role == PowerPointTemplatePlaceholderRole.Image ||
                placeholder.Role == PowerPointTemplatePlaceholderRole.Chart ||
                placeholder.Role == PowerPointTemplatePlaceholderRole.Table) {
                throw new InvalidOperationException("Template placeholder '" + placeholder.Name +
                    "' is not a text placeholder. Use its Bounds for the matching native visual.");
            }

            PowerPointTextBox textBox = AddTextBox(text ?? string.Empty,placeholder.Bounds.Value);
            textBox.Name = placeholder.Name;
            textBox.PlaceholderType = placeholder.PlaceholderType;
            textBox.PlaceholderIndex = placeholder.PlaceholderIndex;
            return textBox;
        }
    }
}
