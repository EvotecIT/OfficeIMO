using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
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
        /// <summary>Keep only zero-based indexes listed in <see cref="PowerPointTemplateCreationOptions.SourceSlideIndexes"/>.</summary>
        Selected
    }

    /// <summary>Options for creating an editable presentation from a `.pptx` or `.potx` template.</summary>
    public sealed class PowerPointTemplateCreationOptions {
        /// <summary>Source-slide retention policy.</summary>
        public PowerPointTemplateSlideRetention SlideRetention { get; set; } =
            PowerPointTemplateSlideRetention.None;

        /// <summary>Zero-based source slide indexes used when <see cref="SlideRetention"/> is Selected.</summary>
        public ISet<int> SourceSlideIndexes { get; } = new HashSet<int>();

        /// <summary>Marks retained source slides hidden, useful for reference or appendix templates.</summary>
        public bool HideRetainedSourceSlides { get; set; }

        /// <summary>Allows replacing an existing output file.</summary>
        public bool Overwrite { get; set; }
    }

    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Copies a `.pptx` or `.potx` template into a new editable `.pptx`, preserving its masters,
        ///     layouts, theme, relationships, and assets while applying an explicit source-slide policy.
        /// </summary>
        internal static PowerPointDocument CreateFromTemplate(string templatePath, string outputPath,
            PowerPointTemplateCreationOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

            string source = Path.GetFullPath(templatePath);
            string destination = Path.GetFullPath(outputPath);
            if (!File.Exists(source)) {
                throw new FileNotFoundException("PowerPoint template was not found.", source);
            }
            string sourceExtension = Path.GetExtension(source);
            if (!string.Equals(sourceExtension, ".pptx", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(sourceExtension, ".potx", StringComparison.OrdinalIgnoreCase)) {
                throw new NotSupportedException("Template input must be a .pptx or .potx file.");
            }
            if (!string.Equals(Path.GetExtension(destination), ".pptx", StringComparison.OrdinalIgnoreCase)) {
                throw new ArgumentException("Template output must use the .pptx extension.", nameof(outputPath));
            }
            if (string.Equals(source, destination, StringComparison.OrdinalIgnoreCase)) {
                throw new InvalidOperationException("Template source and output paths must be different.");
            }

            PowerPointTemplateCreationOptions resolved = options ?? new PowerPointTemplateCreationOptions();
            OfficeFileCommit.EnsureTargetDirectory(destination);
            string stagingPath = OfficeFileCommit.CreateStagingPath(destination);
            try {
                bool isTemplate = string.Equals(sourceExtension, ".potx", StringComparison.OrdinalIgnoreCase);
                if (!isTemplate || !TryCreateOwnedTemplate(source, stagingPath, resolved)) {
                    File.Copy(source, stagingPath, overwrite: false);
                    if (isTemplate) {
                        using PresentationDocument document = PresentationDocument.Open(stagingPath, true);
                        document.ChangeDocumentType(PresentationDocumentType.Presentation);
                        document.Save();
                    }

                    using PowerPointDocument presentation = Load(stagingPath);
                    presentation.ApplyTemplateSlideRetention(resolved);
                    presentation.Save();
                }

                OfficeFileCommit.CommitTemporaryFile(
                    stagingPath,
                    destination,
                    resolved.Overwrite
                        ? OfficeFileCommit.ConflictPolicy.Replace
                        : OfficeFileCommit.ConflictPolicy.FailIfExists);
                stagingPath = string.Empty;
                return Load(destination);
            } finally {
                OfficeFileCommit.DeleteIfExists(stagingPath);
            }
        }

        private static bool TryCreateOwnedTemplate(string inputPath, string stagingPath, PowerPointTemplateCreationOptions options) {
            if (options.SlideRetention is not (PowerPointTemplateSlideRetention.None or PowerPointTemplateSlideRetention.All
                    or PowerPointTemplateSlideRetention.Selected)
                || new FileInfo(inputPath).IsReadOnly) return false;
            byte[] converted;
            try {
                using Stream source = File.OpenRead(inputPath);
                if (source.Length > PowerPointLoadOptions.DefaultMaxInputBytes) return false;
                using PowerPointDocument? template = TryOpenDeferredPackage(source, filePath: null, associatedStream: null,
                    new PowerPointLoadOptions { PersistenceMode = DocumentPersistenceMode.Explicit });
                if (template == null || template._loadedDocumentType != PresentationDocumentType.Template ||
                    template._loadedPackage is not { HasDuplicateContentTypes: false } package ||
                    package.GetRelationships(null).Any(edge => edge.IsExternal) || template.EditablePackage is not { } editable ||
                    !CanProjectTemplateContentTypes(editable)) return false;
                int selectedCount = options.SourceSlideIndexes.Count;
                bool clearsSlides = options.SlideRetention == PowerPointTemplateSlideRetention.None ||
                    options.SlideRetention == PowerPointTemplateSlideRetention.Selected && selectedCount == 0;
                bool removesSelection = options.SlideRetention == PowerPointTemplateSlideRetention.Selected &&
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
            using Stream output = File.Open(stagingPath, FileMode.CreateNew);
            output.Write(converted, 0, converted.Length);
            return true;
        }

        private static bool CanProjectTemplateContentTypes(OfficeOpcEditablePackage package) {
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
                if (string.IsNullOrEmpty(name) || (!byExtension && !package.PartExists(name!)) || string.IsNullOrEmpty(mediaType) ||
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
            if (TryClearPackageSlides()) return;
            SlideIdList? slideIdList = PresentationRoot.SlideIdList;
            if (slideIdList != null) {
                SlideId[] slides = slideIdList.Elements<SlideId>().ToArray();
                var removedIds = new HashSet<string?>(slides.Select(PowerPointUtils.GetRelationshipIdValue), StringComparer.Ordinal);
                RemoveSdkCustomShowSlideEntries(removedIds.Contains);
                foreach (SlideId slideId in slides) {
                    string? relationshipId = PowerPointUtils.GetRelationshipIdValue(slideId);
                    slideId.Remove();
                    if (string.IsNullOrWhiteSpace(relationshipId)) continue;
                    try {
                        OpenXmlPart part = SdkPresentationPart.GetPartById(relationshipId!);
                        SdkPresentationPart.DeletePart(part);
                    } catch (ArgumentOutOfRangeException) {
                        // Damaged source templates can carry stale slide relationships; the ID is still removed.
                    }
                }
            }

            LoadedSlides.Clear();
            SyncSectionsWithSlides();
            PresentationRoot.Save();
        }

        /// <summary>Adds a slide using a layout selected from a template inventory.</summary>
        public PowerPointSlide AddSlide(PowerPointTemplateLayoutInfo layout) {
            ArgumentNullException.ThrowIfNull(layout);
            return AddSlide(layout.MasterIndex, layout.LayoutIndex);
        }

        private bool ApplyTemplateSlideRetention(PowerPointTemplateCreationOptions options, bool ownedOnly = false) {
            if (options.SlideRetention == PowerPointTemplateSlideRetention.None) {
                return ClearTemplateSlides(ownedOnly);
            }

            if (options.SlideRetention == PowerPointTemplateSlideRetention.Selected) {
                int originalCount = Slides.Count;
                foreach (int index in options.SourceSlideIndexes) {
                    if (index < 0 || index >= originalCount) {
                        if (ownedOnly) return false;
                        throw new ArgumentOutOfRangeException(nameof(options.SourceSlideIndexes),
                            "Selected source slide index " + index + " is outside the template slide range.");
                    }
                }

                if (options.SourceSlideIndexes.Count == 0) {
                    return ClearTemplateSlides(ownedOnly);
                }

                for (int slideIndex = originalCount - 1; slideIndex >= 0; slideIndex--) {
                    if (options.SourceSlideIndexes.Contains(slideIndex)) continue;
                    if (ownedOnly) {
                        if (!TryRemoveSlideWithoutSdk(slideIndex)) return false;
                    } else {
                        RemoveSlide(slideIndex);
                    }
                }
            }

            if (options.HideRetainedSourceSlides) {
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
