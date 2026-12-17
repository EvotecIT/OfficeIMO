using OfficeIMO.OpenXml.Internal;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Presentation-level feature and compatibility report.
    /// </summary>
    public sealed class PowerPointFeatureReport {
        private readonly List<PowerPointFeatureFinding> _features = new();

        internal PowerPointFeatureReport(IReadOnlyList<PowerPointFeatureFinding> features) {
            ArgumentNullException.ThrowIfNull(features);
            _features.AddRange(features);
        }

        /// <summary>
        /// Features discovered in the presentation.
        /// </summary>
        public IReadOnlyList<PowerPointFeatureFinding> Features => _features;

        /// <summary>
        /// Features OfficeIMO can author or edit directly.
        /// </summary>
        public IReadOnlyList<PowerPointFeatureFinding> EditableFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Editable)
            .ToArray();

        /// <summary>
        /// Features OfficeIMO can partly author or edit.
        /// </summary>
        public IReadOnlyList<PowerPointFeatureFinding> PartiallyEditableFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.PartiallyEditable)
            .ToArray();

        /// <summary>
        /// Advanced features OfficeIMO should preserve but cannot fully author or edit yet.
        /// </summary>
        public IReadOnlyList<PowerPointFeatureFinding> PreservedFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Preserved)
            .ToArray();

        /// <summary>
        /// Features OfficeIMO does not meaningfully support yet.
        /// </summary>
        public IReadOnlyList<PowerPointFeatureFinding> UnsupportedFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Unsupported)
            .ToArray();

        /// <summary>
        /// Whether the presentation contains non-editable advanced features that should be checked before edit-heavy round trips.
        /// </summary>
        public bool HasAdvancedFeatures => PreservedFeatures.Count > 0 || UnsupportedFeatures.Count > 0;

        /// <summary>
        /// Returns discovered features matching the provided feature names.
        /// </summary>
        /// <param name="featureName">First filter to match.</param>
        /// <param name="additionalNames">Additional filters to match.</param>
        public IReadOnlyList<PowerPointFeatureFinding> FindFeatures(string featureName, params string[] additionalNames) {
            ArgumentNullException.ThrowIfNull(additionalNames);
            return FindFeatures(new[] { featureName }.Concat(additionalNames));
        }

        /// <summary>
        /// Returns discovered features matching the provided feature names.
        /// </summary>
        /// <param name="featureNames">Feature names to match, for example <c>VBA macros</c> or <c>Digital signatures</c>.</param>
        public IReadOnlyList<PowerPointFeatureFinding> FindFeatures(IEnumerable<string> featureNames) {
            ArgumentNullException.ThrowIfNull(featureNames);
            var names = new HashSet<string>(featureNames.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
            if (names.Count == 0) return Array.Empty<PowerPointFeatureFinding>();

            return _features
                .Where(feature => names.Contains(feature.Name))
                .ToArray();
        }

        /// <summary>
        /// Returns discovered features with one of the provided support levels.
        /// </summary>
        /// <param name="supportLevel">First filter to match.</param>
        /// <param name="additionalLevels">Additional filters to match.</param>
        public IReadOnlyList<PowerPointFeatureFinding> FindFeatures(OfficeFeatureSupportLevel supportLevel, params OfficeFeatureSupportLevel[] additionalLevels) {
            ArgumentNullException.ThrowIfNull(additionalLevels);
            return FindFeatures(new[] { supportLevel }.Concat(additionalLevels));
        }

        /// <summary>
        /// Returns discovered features with one of the provided support levels.
        /// </summary>
        /// <param name="supportLevels">Support levels to match.</param>
        public IReadOnlyList<PowerPointFeatureFinding> FindFeatures(IEnumerable<OfficeFeatureSupportLevel> supportLevels) {
            ArgumentNullException.ThrowIfNull(supportLevels);

            var levels = new HashSet<OfficeFeatureSupportLevel>(supportLevels);
            return _features
                .Where(feature => levels.Contains(feature.SupportLevel))
                .ToArray();
        }

        /// <summary>
        /// Throws when the presentation contains unsupported features.
        /// </summary>
        public PowerPointFeatureReport EnsureNoUnsupportedFeatures() {
            if (UnsupportedFeatures.Count > 0) {
                ThrowBlockedFeatures("Unsupported presentation features", UnsupportedFeatures);
            }

            return this;
        }

        /// <summary>
        /// Throws when the presentation contains preserve-only or unsupported advanced features.
        /// </summary>
        public PowerPointFeatureReport EnsureNoAdvancedFeatures() {
            if (HasAdvancedFeatures) {
                ThrowBlockedFeatures("Advanced presentation features need review before edit-heavy round trips", PreservedFeatures.Concat(UnsupportedFeatures));
            }

            return this;
        }

        /// <summary>
        /// Throws when the presentation contains any of the named features.
        /// </summary>
        /// <param name="featureName">First filter to match.</param>
        /// <param name="additionalNames">Additional filters to match.</param>
        public PowerPointFeatureReport EnsureNoFeatures(string featureName, params string[] additionalNames) {
            ArgumentNullException.ThrowIfNull(additionalNames);
            return EnsureNoFeatures(new[] { featureName }.Concat(additionalNames));
        }

        /// <summary>
        /// Throws when the presentation contains any of the named features.
        /// </summary>
        /// <param name="featureNames">Feature names to reject, for example <c>VBA macros</c> or <c>Digital signatures</c>.</param>
        public PowerPointFeatureReport EnsureNoFeatures(IEnumerable<string> featureNames) {
            var matches = FindFeatures(featureNames)
                .Where(feature => feature.Count > 0)
                .ToArray();
            if (matches.Length > 0) {
                ThrowBlockedFeatures("Presentation contains blocked features", matches);
            }

            return this;
        }

        /// <summary>
        /// Throws when the presentation contains any features with the provided support levels.
        /// </summary>
        /// <param name="supportLevel">First filter to match.</param>
        /// <param name="additionalLevels">Additional filters to match.</param>
        public PowerPointFeatureReport EnsureNoFeatures(OfficeFeatureSupportLevel supportLevel, params OfficeFeatureSupportLevel[] additionalLevels) {
            ArgumentNullException.ThrowIfNull(additionalLevels);
            return EnsureNoFeatures(new[] { supportLevel }.Concat(additionalLevels));
        }

        /// <summary>
        /// Throws when the presentation contains any features with the provided support levels.
        /// </summary>
        /// <param name="supportLevels">Support levels to reject.</param>
        public PowerPointFeatureReport EnsureNoFeatures(IEnumerable<OfficeFeatureSupportLevel> supportLevels) {
            var matches = FindFeatures(supportLevels)
                .Where(feature => feature.Count > 0)
                .ToArray();
            if (matches.Length > 0) {
                ThrowBlockedFeatures("Presentation contains blocked feature support levels", matches);
            }

            return this;
        }

        /// <summary>
        /// Returns a compact Markdown report of discovered presentation features and support status.
        /// </summary>
        public string ToMarkdown() {
            var builder = new StringBuilder();
            builder.AppendLine("# PowerPoint Feature Report");
            builder.AppendLine();
            builder.AppendLine($"Total findings: {Features.Count}");
            builder.AppendLine($"Editable features: {EditableFeatures.Count}");
            builder.AppendLine($"Partially editable features: {PartiallyEditableFeatures.Count}");
            builder.AppendLine($"Preserved features: {PreservedFeatures.Count}");
            builder.AppendLine($"Unsupported features: {UnsupportedFeatures.Count}");
            builder.AppendLine();
            builder.AppendLine("| Category | Feature | Count | Support | Scope | Note | Details |");
            builder.AppendLine("| --- | --- | --- | --- | --- | --- | --- |");

            foreach (PowerPointFeatureFinding feature in Features) {
                builder.Append("| ");
                builder.Append(EscapeMarkdownCell(feature.Category));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(feature.Name));
                builder.Append(" | ");
                builder.Append(feature.Count);
                builder.Append(" | ");
                builder.Append(feature.SupportLevel);
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(feature.Scope ?? string.Empty));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(feature.Note));
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(FormatDetails(feature.Details)));
                builder.AppendLine(" |");
            }

            return builder.ToString();
        }

        private static string FormatDetails(IReadOnlyList<string> details) {
            if (details.Count == 0) return string.Empty;
            const int maxDetails = 8;
            if (details.Count <= maxDetails) {
                return string.Join("; ", details);
            }

            return string.Join("; ", details.Take(maxDetails)) + $"; +{details.Count - maxDetails} more";
        }

        private static string EscapeMarkdownCell(string value) {
            return value.Replace("\\", "\\\\").Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
        }

        private static void ThrowBlockedFeatures(string message, IEnumerable<PowerPointFeatureFinding> findings) {
            var formatted = findings
                .OrderBy(feature => feature.Name, StringComparer.OrdinalIgnoreCase)
                .Select(FormatBlockedFeature)
                .ToArray();
            throw new InvalidOperationException(message + ": " + string.Join(", ", formatted));
        }

        private static string FormatBlockedFeature(PowerPointFeatureFinding feature) {
            string summary = $"{feature.Name} ({feature.Count}, {feature.SupportLevel})";
            if (feature.Details.Count == 0) {
                return summary;
            }

            const int maxDetails = 3;
            string details = string.Join("; ", feature.Details.Take(maxDetails));
            if (feature.Details.Count > maxDetails) {
                details += $"; +{feature.Details.Count - maxDetails} more";
            }

            return summary + " [" + details + "]";
        }
    }

    /// <summary>
    /// One feature discovered in a presentation.
    /// </summary>
    public sealed class PowerPointFeatureFinding {
        internal PowerPointFeatureFinding(string category, string name, OfficeFeatureSupportLevel supportLevel, int count, string? scope,
            string note, IReadOnlyList<string>? details = null) {
            Category = string.IsNullOrWhiteSpace(category) ? throw new ArgumentNullException(nameof(category)) : category;
            Name = string.IsNullOrWhiteSpace(name) ? throw new ArgumentNullException(nameof(name)) : name;
            SupportLevel = supportLevel;
            Count = count;
            Scope = string.IsNullOrWhiteSpace(scope) ? null : scope;
            Note = string.IsNullOrWhiteSpace(note) ? string.Empty : note;
            Details = details ?? Array.Empty<string>();
        }

        /// <summary>
        /// Broad feature area, for example content, visualization, or compatibility.
        /// </summary>
        public string Category { get; }

        /// <summary>
        /// Feature name.
        /// </summary>
        public string Name { get; }

        /// <summary>
        /// OfficeIMO support status for this feature.
        /// </summary>
        public OfficeFeatureSupportLevel SupportLevel { get; }

        /// <summary>
        /// Number of matching items discovered.
        /// </summary>
        public int Count { get; }

        /// <summary>
        /// Optional presentation or package scope.
        /// </summary>
        public string? Scope { get; }

        /// <summary>
        /// Short explanation of what OfficeIMO can do with this feature today.
        /// </summary>
        public string Note { get; }

        /// <summary>
        /// Optional package, relationship, or slide details that explain where the feature was found.
        /// </summary>
        public IReadOnlyList<string> Details { get; }
    }

    public sealed partial class PowerPointDocument {
        private const int MaxFeatureInspectionParts = 100_000;
        private const int MaxFeatureInspectionRelationships = 500_000;
        private const int MaxFeatureInspectionDepth = 128;

        /// <summary>
        /// Inspects presentation features and reports which ones OfficeIMO can edit, partially edit, preserve, or does not support yet.
        /// </summary>
        public PowerPointFeatureReport InspectFeatures() {
            ThrowIfDisposed();

            var features = new List<PowerPointFeatureFinding>();
            using LegacyPptPackageView package = LegacyPptPackageView.Inspect(this);
            var allParts = EnumerateFeatureParts(package).ToList();
            var packageFoundationDetails = DescribePackageFoundationParts(allParts);
            var tableMetadataDetails = DescribeTableMetadata();
            var chartDetails = DescribeParts(allParts.Where(part => part.IsOfficeRelationship("chart")));
            var diagramDetails = DescribeDiagramParts(allParts);
            var safeChartWorkbookParts = GetSafeChartWorkbookParts(allParts);
            var chartWorkbookDetails = DescribeParts(safeChartWorkbookParts);
            var chartCompanionDetails = DescribePartsByUriOrContentType(allParts, "chartStyle")
                .Concat(DescribePartsByUriOrContentType(allParts, "chartColorStyle"))
                .Concat(chartWorkbookDetails)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            var externalHyperlinkDetails = DescribeExternalHyperlinkRelationships(allParts);
            var externalPackageRelationshipDetails = DescribeExternalPackageRelationships(allParts);

            Add(features, "Structure", "Slides", OfficeFeatureSupportLevel.Editable, Slides.Count, null,
                "Slides can be authored, duplicated, imported, hidden, reordered, and removed.");
            Add(features, "Structure", "PowerPoint package scaffolding", OfficeFeatureSupportLevel.Editable, packageFoundationDetails.Count, null,
                "Presentation, layout, master, theme, view, table-style, notes-master, and thumbnail parts are created or preserved as package foundation. Slide masters and layouts can be added, duplicated, renamed, designed, and removed.",
                packageFoundationDetails);
            Add(features, "Structure", "Sections", OfficeFeatureSupportLevel.Editable, GetSections().Count, null,
                "Sections can be authored, inspected, renamed, moved, and synchronized with slides.");
            PowerPointCustomShow[] customShows = CustomShows.ToArray();
            IReadOnlyList<string> unsafeCustomShowDetails =
                DescribeUnsafeCustomShowStructure();
            bool customShowsAreEditable = unsafeCustomShowDetails.Count == 0;
            Add(features, "Presentation", "Custom shows", customShowsAreEditable
                    ? OfficeFeatureSupportLevel.Editable
                    : OfficeFeatureSupportLevel.Preserved,
                Math.Max(customShows.Length,
                    unsafeCustomShowDetails.Count == 0 ? 0 : 1), null,
                customShowsAreEditable
                    ? "Named slide sequences can be authored, inspected, renamed, reordered, and removed while linked actions remain synchronized."
                    : "Malformed or producer-extended custom-show structures are preserved but are not safe for the editable custom-show surface.",
                customShowsAreEditable
                    ? customShows.Select(show => $"{show.Name}: {show.Slides.Count} slide(s)").ToList()
                    : unsafeCustomShowDetails);
            Add(features, "Content", "Text boxes", OfficeFeatureSupportLevel.Editable, Slides.Sum(CountSlideTextBoxes), null,
                "Text boxes, runs, common formatting, markdown import, hyperlinks, and replacement are editable.");
            Add(features, "Content", "Tables", OfficeFeatureSupportLevel.Editable, Slides.Sum(CountSlideTables), null,
                "Tables, cells, text, merges, dimensions, fills, borders, alignment, banding flags, and typed object binding are editable.");
            Add(features, "Content", "Table style metadata", OfficeFeatureSupportLevel.Editable, tableMetadataDetails.Count, null,
                "Generated tables include PowerPoint-style table IDs, banding metadata, row and column IDs, and language-aware cell text defaults.",
                tableMetadataDetails);
            Add(features, "Visualization", "Charts", OfficeFeatureSupportLevel.PartiallyEditable, Math.Max(Slides.Sum(slide => slide.Charts.Count()), chartDetails.Count), null,
                "Common charts are editable and rendered directly. Imported 3-D bar, line, area, and pie charts plus of-pie, stock, and surface charts with compatible referenced caches and workbooks expose in-place data editing and an explicit 2-D semantic export projection; other producer storage and chart families remain preservation-only with diagnostics.",
                chartDetails.Concat(chartCompanionDetails).Distinct(StringComparer.OrdinalIgnoreCase).ToList());
            Add(features, "Media", "Images", OfficeFeatureSupportLevel.PartiallyEditable, Slides.Sum(CountSlideImages), null,
                "Images can be inserted and inspected in common slide scenarios; advanced drawing behaviors remain partial.");
            Add(features, "Media", "Audio and video", OfficeFeatureSupportLevel.PartiallyEditable, Slides.Sum(CountSlideMedia), null,
                "Linked and embedded audio and video expose targets, payload replacement, poster frames, volume, mute, loop, stopped visibility, video full-screen, trim, fade, and playback timing. Unmodeled producer metadata remains preserved.",
                DescribePartsByUriOrContentType(allParts, "media"));
            Add(features, "Media", "Legacy media metadata",
                OfficeFeatureSupportLevel.Preserved,
                LegacyPptMediaDetails.Count, null,
                "Linked, device-based, or legacy-only playback metadata from binary PowerPoint remains available for exact binary preservation but is not editable in the Open XML media surface.",
                LegacyPptMediaDetails);
            Add(features, "Visualization", "SmartArt", OfficeFeatureSupportLevel.PartiallyEditable, Math.Max(Slides.Sum(CountSlideSmartArt), diagramDetails.Count), null,
                "Supported SmartArt families expose node text, sibling order, and safe parent topology editing. Unsupported layouts, cycles, node-set changes, and meaning-changing connections are preserved or rejected explicitly.",
                diagramDetails);
            var richNotesDetails = DescribeRichNotesContent();
            Add(features, "Presentation", "Speaker notes", OfficeFeatureSupportLevel.Editable, Slides.Count(slide => !NotesPartForReport(slide).IsNone), null,
                "Speaker notes can be authored, inspected, updated, and preserved.");
            Add(features, "Presentation", "Rich notes content", OfficeFeatureSupportLevel.Preserved, richNotesDetails.Count, null,
                "Notes-page drawings beyond speaker text are detected as preserve-only presentation content.",
                richNotesDetails);
            Add(features, "Presentation", "Slide transitions", OfficeFeatureSupportLevel.Editable, Slides.Count(HasTransitionMarkup), null,
                "Common transitions, Morph fallback markup, speed, duration, advance timing, and transition sound actions can be authored and round-tripped.");
            Add(features, "Media", "Transition and action sounds",
                OfficeFeatureSupportLevel.Editable,
                Slides.Sum(CountTransitionAndActionSounds), null,
                "Embedded sounds referenced by slide transitions and shape or text actions are detected and round-tripped.");
            var unsupportedTransitionDetails = DescribeUnsupportedTransitionMarkup();
            Add(features, "Presentation", "Unsupported transition markup", OfficeFeatureSupportLevel.Preserved, unsupportedTransitionDetails.Count, null,
                "Transition markup not mapped by OfficeIMO is detected as preserve-only slide metadata.",
                unsupportedTransitionDetails);
            int classicAnimationCount = Slides
                .Where(slide => slide.HasOnlyClassicAnimationTiming())
                .Sum(slide => slide.ClassicAnimations.Count);
            Add(features, "Presentation", "Classic animations",
                OfficeFeatureSupportLevel.Editable,
                classicAnimationCount, null,
                "Classic shape and text entrance effects, paragraph builds, order, automatic advance, after-effects, and sounds can be authored, inspected, and round-tripped.");
            int typedTimelineActionCount = Slides.Sum(CountTypedTimelineActions);
            Add(features, "Presentation", "Typed timeline actions",
                OfficeFeatureSupportLevel.Editable,
                typedTimelineActionCount, null,
                "Motion, rotation, command, duration, and media playback actions can be appended, edited, or removed incrementally without rebuilding unrelated timing sequences.");
            var advancedTimingDetails = DescribeAdvancedTimingMarkup();
            Add(features, "Presentation", "Animations and timing", OfficeFeatureSupportLevel.Preserved, advancedTimingDetails.Count, null,
                "Color, scale, set, producer extensions, and other unmodeled timing nodes remain inspectable and are preserved unless explicitly targeted.",
                advancedTimingDetails);
            Add(features, "Content", "External relationships", OfficeFeatureSupportLevel.PartiallyEditable, externalHyperlinkDetails.Count, null,
                "External hyperlinks can be authored and inspected.",
                externalHyperlinkDetails);
            Add(features, "Compatibility", "External package relationships", OfficeFeatureSupportLevel.Preserved, externalPackageRelationshipDetails.Count, null,
                "Linked package relationships outside hyperlink markup are detected as preserve-only package metadata.",
                externalPackageRelationshipDetails);

            FeaturePart[] commentParts = allParts.Where(IsCommentPart).ToArray();
            List<string> commentDetails = DescribeParts(commentParts);
            bool hasUnsupportedCommentParts = commentParts.Any(HasUnsupportedCommentMarkup) || !HasEditableCommentGraph();
            OfficeFeatureSupportLevel commentSupportLevel =
                hasUnsupportedCommentParts
                    ? OfficeFeatureSupportLevel.Preserved
                    : OfficeFeatureSupportLevel.Editable;
            var customXmlDetails = DescribePartsByUri(allParts, "/customXml/");
            PowerPointEmbeddedObject[] editableOleObjects = Slides
                .SelectMany(slide => slide.EmbeddedObjects).ToArray();
            PowerPointEmbeddedObject[] embeddedOleObjects = editableOleObjects
                .Where(ole => ole.IsEmbedded).ToArray();
            PowerPointEmbeddedObject[] linkedOpenXmlOleObjects = editableOleObjects
                .Where(ole => ole.IsLinked).ToArray();
            var editableOleParts = new HashSet<string>(embeddedOleObjects.Select(ole => ole.EmbeddedPartRef.Name),
                StringComparer.OrdinalIgnoreCase);
            var embeddedPackageDetails = DescribeNonChartEmbeddedPackageParts(
                allParts, editableOleParts, safeChartWorkbookParts);
            var linkedOleDetails = linkedOpenXmlOleObjects.Select(ole =>
                    $"{ole.Name ?? "OLE object"}: {ole.ProgId ?? "Package"}, {ole.LinkUri}")
                .Concat(LegacyPptLinkedOleDetails).ToList();
            var activeXControlDetails = DescribeActiveXControlParts(allParts)
                .Concat(LegacyPptActiveXDetails)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            FeaturePart[] vbaParts = allParts.Where(part => part.HasContentType(VbaProjectContentType)).ToArray();
            List<string> vbaDetails = DescribeParts(vbaParts);
            LegacyPptPartView project = package.Presentation.RelatedPart(VbaProjectRelationshipType);
            bool hasEditableVbaProject = vbaParts.Length == 1
                && vbaParts[0].Part.Equals(project)
                && IsValidEditableVbaProject(project);
            OfficeFeatureSupportLevel vbaSupportLevel = vbaParts.Length == 0 || hasEditableVbaProject
                ? OfficeFeatureSupportLevel.Editable
                : OfficeFeatureSupportLevel.Preserved;
            var webExtensionDetails = DescribeWebExtensionParts(allParts);
            var signatureDetails = DescribeDigitalSignatureParts(allParts);
            if (package.PackageRelatedPart(ExtendedPropertiesRelationshipType).Root.Child(OfficeXmlNamespaces.ExtendedProperties, "DigSig").Exists) {
                signatureDetails.Add("Extended application properties contain digital signature metadata.");
            }

            Add(features, "Review", "Comments", commentSupportLevel, commentDetails.Count, null,
                hasUnsupportedCommentParts
                    ? "Plain classic and modern comment graphs are editable; rich or unrecognized comment structures and additional comment metadata are preserved without destructive mutation."
                    : "Classic comments and modern threaded comments/replies can be created, edited, reassigned, and removed; classic comments also round-trip through binary PPT.",
                commentDetails);
            Add(features, "Compatibility", "Custom XML parts", OfficeFeatureSupportLevel.Preserved, customXmlDetails.Count, null,
                "Custom XML parts are preserve-only package metadata.",
                customXmlDetails);
            Add(features, "Compatibility", "Embedded OLE objects",
                OfficeFeatureSupportLevel.Editable,
                embeddedOleObjects.Length, null,
                "Embedded OLE compound objects expose their ProgID, display mode, color-follow setting, exact storage bytes, geometry, duplication, and removal through the normal slide model.",
                embeddedOleObjects.Select(ole =>
                    $"{ole.Name ?? "OLE object"}: {ole.ProgId ?? "Package"}, {ole.ContentType}").ToList());
            Add(features, "Compatibility", "Embedded packages", OfficeFeatureSupportLevel.Preserved, embeddedPackageDetails.Count, null,
                "Unreferenced or unrecognized embedded package parts remain preserve-only package content.",
                embeddedPackageDetails);
            Add(features, "Compatibility", "Linked OLE objects",
                linkedOpenXmlOleObjects.Length > 0
                    ? OfficeFeatureSupportLevel.PartiallyEditable
                    : OfficeFeatureSupportLevel.Preserved,
                linkedOleDetails.Count, null,
                "Open XML linked OLE targets, ProgID, automatic refresh, geometry, duplication, and removal are editable. Binary linked OLE metadata and cached compound storage remain typed and preservation-aware.",
                linkedOleDetails);
            Add(features, "Compatibility", "ActiveX controls", OfficeFeatureSupportLevel.Preserved, activeXControlDetails.Count, null,
                "ActiveX metadata and native control storage are detected and retained as preserve-only advanced presentation content.",
                activeXControlDetails);
            Add(features, "Compatibility", "VBA macros",
                vbaSupportLevel,
                vbaDetails.Count, null,
                vbaSupportLevel == OfficeFeatureSupportLevel.Editable
                    ? "VBA project compound storages can be inspected, added, replaced, removed, and preserved through macro-enabled saves; OfficeIMO does not edit or sign VBA modules."
                    : "Unrecognized or malformed VBA project parts, including projects with related signature or cache parts, are preserved as package content but cannot be safely mutated through the VBA project API.",
                vbaDetails);
            Add(features, "Compatibility", "Web extensions and task panes", OfficeFeatureSupportLevel.Preserved, webExtensionDetails.Count, null,
                "Office add-in and task-pane package metadata is detected as preserve-only advanced content.",
                webExtensionDetails);
            Add(features, "Compatibility", "Digital signatures", OfficeFeatureSupportLevel.Unsupported, signatureDetails.Count, null,
                "Packages are signed with SignPackage and checked with ValidateSignatures. Editing a signed presentation invalidates its existing signatures, so sign again after saving.",
                signatureDetails);

            return new PowerPointFeatureReport(features);
        }

        private static void Add(List<PowerPointFeatureFinding> features, string category, string name, OfficeFeatureSupportLevel supportLevel,
            int count, string? scope, string note, IReadOnlyList<string>? details = null) {
            if (count <= 0 && supportLevel != OfficeFeatureSupportLevel.Editable) {
                return;
            }

            features.Add(new PowerPointFeatureFinding(category, name, supportLevel, count, scope, note, details));
        }

    }
}
