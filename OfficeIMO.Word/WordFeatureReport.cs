using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    /// <summary>
    /// Document-level feature and compatibility report.
    /// </summary>
    public sealed partial class WordFeatureReport {
        private readonly List<WordFeatureFinding> _features = new List<WordFeatureFinding>();

        internal WordFeatureReport(IReadOnlyList<WordFeatureFinding> features) {
            ArgumentNullException.ThrowIfNull(features);
            _features.AddRange(features);
        }

        /// <summary>
        /// Features discovered in the document.
        /// </summary>
        public IReadOnlyList<WordFeatureFinding> Features => _features;

        /// <summary>
        /// Features OfficeIMO can author or edit directly.
        /// </summary>
        public IReadOnlyList<WordFeatureFinding> EditableFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Editable)
            .ToArray();

        /// <summary>
        /// Features OfficeIMO can partly author or edit.
        /// </summary>
        public IReadOnlyList<WordFeatureFinding> PartiallyEditableFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.PartiallyEditable)
            .ToArray();

        /// <summary>
        /// Advanced features OfficeIMO should preserve but cannot fully author or edit yet.
        /// </summary>
        public IReadOnlyList<WordFeatureFinding> PreservedFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Preserved)
            .ToArray();

        /// <summary>
        /// Features OfficeIMO does not meaningfully support yet.
        /// </summary>
        public IReadOnlyList<WordFeatureFinding> UnsupportedFeatures => _features
            .Where(feature => feature.SupportLevel == OfficeFeatureSupportLevel.Unsupported)
            .ToArray();

        /// <summary>
        /// Whether the document contains non-editable advanced features that should be checked before edit-heavy round trips.
        /// </summary>
        public bool HasAdvancedFeatures => PreservedFeatures.Count > 0 || UnsupportedFeatures.Count > 0;

        /// <summary>
        /// Returns discovered features matching the provided feature names.
        /// </summary>
        /// <param name="featureNames">Feature names to match, for example <c>VBA macros</c> or <c>Digital signatures</c>.</param>
        public IReadOnlyList<WordFeatureFinding> FindFeatures(params string[] featureNames) {
            return FindFeatures((IEnumerable<string>)featureNames);
        }

        /// <summary>
        /// Returns discovered features matching the provided feature names.
        /// </summary>
        /// <param name="featureNames">Feature names to match, for example <c>VBA macros</c> or <c>Digital signatures</c>.</param>
        public IReadOnlyList<WordFeatureFinding> FindFeatures(IEnumerable<string> featureNames) {
            ArgumentNullException.ThrowIfNull(featureNames);
            var names = new HashSet<string>(featureNames.Where(name => !string.IsNullOrWhiteSpace(name)), StringComparer.OrdinalIgnoreCase);
            if (names.Count == 0) return Array.Empty<WordFeatureFinding>();

            return _features
                .Where(feature => names.Contains(feature.Name))
                .ToArray();
        }

        /// <summary>
        /// Returns discovered features with one of the provided support levels.
        /// </summary>
        /// <param name="supportLevels">Support levels to match.</param>
        public IReadOnlyList<WordFeatureFinding> FindFeatures(params OfficeFeatureSupportLevel[] supportLevels) {
            ArgumentNullException.ThrowIfNull(supportLevels);
            if (supportLevels.Length == 0) return Array.Empty<WordFeatureFinding>();

            var levels = new HashSet<OfficeFeatureSupportLevel>(supportLevels);
            return _features
                .Where(feature => levels.Contains(feature.SupportLevel))
                .ToArray();
        }

        /// <summary>
        /// Throws when the document contains unsupported features.
        /// </summary>
        public WordFeatureReport EnsureNoUnsupportedFeatures() {
            if (UnsupportedFeatures.Count > 0) {
                ThrowBlockedFeatures("Unsupported document features", UnsupportedFeatures);
            }

            return this;
        }

        /// <summary>
        /// Throws when the document contains preserve-only or unsupported advanced features.
        /// </summary>
        public WordFeatureReport EnsureNoAdvancedFeatures() {
            if (HasAdvancedFeatures) {
                ThrowBlockedFeatures("Advanced document features need review before edit-heavy round trips", PreservedFeatures.Concat(UnsupportedFeatures));
            }

            return this;
        }

        /// <summary>
        /// Throws when the document contains any of the named features.
        /// </summary>
        /// <param name="featureNames">Feature names to reject, for example <c>VBA macros</c> or <c>Digital signatures</c>.</param>
        public WordFeatureReport EnsureNoFeatures(params string[] featureNames) {
            return EnsureNoFeatures((IEnumerable<string>)featureNames);
        }

        /// <summary>
        /// Throws when the document contains any of the named features.
        /// </summary>
        /// <param name="featureNames">Feature names to reject, for example <c>VBA macros</c> or <c>Digital signatures</c>.</param>
        public WordFeatureReport EnsureNoFeatures(IEnumerable<string> featureNames) {
            var matches = FindFeatures(featureNames);
            if (matches.Count > 0) {
                ThrowBlockedFeatures("Document contains blocked features", matches);
            }

            return this;
        }

        /// <summary>
        /// Throws when the document contains any features with the provided support levels.
        /// </summary>
        /// <param name="supportLevels">Support levels to reject.</param>
        public WordFeatureReport EnsureNoFeatures(params OfficeFeatureSupportLevel[] supportLevels) {
            var matches = FindFeatures(supportLevels);
            if (matches.Count > 0) {
                ThrowBlockedFeatures("Document contains blocked feature support levels", matches);
            }

            return this;
        }

        /// <summary>
        /// Returns a compact Markdown report of discovered document features and support status.
        /// </summary>
        public string ToMarkdown() {
            var builder = new StringBuilder();
            builder.AppendLine("# Word Feature Report");
            builder.AppendLine();
            builder.AppendLine($"Total findings: {Features.Count}");
            builder.AppendLine($"Editable features: {EditableFeatures.Count}");
            builder.AppendLine($"Partially editable features: {PartiallyEditableFeatures.Count}");
            builder.AppendLine($"Preserved features: {PreservedFeatures.Count}");
            builder.AppendLine($"Unsupported features: {UnsupportedFeatures.Count}");
            builder.AppendLine();
            builder.AppendLine("| Category | Feature | Count | Support | Scope | Note | Details |");
            builder.AppendLine("| --- | --- | --- | --- | --- | --- | --- |");

            foreach (WordFeatureFinding feature in Features) {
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

            builder.AppendLine();
            builder.AppendLine("## Capability Preflight");
            builder.AppendLine();
            builder.AppendLine("| Capability | Available | Diagnostics |");
            builder.AppendLine("| --- | --- | --- |");
            foreach (WordPreflightCapability capability in global::OfficeIMO.Internal.EnumCompat.GetValues<WordPreflightCapability>()) {
                builder.Append("| ");
                builder.Append(capability);
                builder.Append(" | ");
                builder.Append(Can(capability) ? "Yes" : "No");
                builder.Append(" | ");
                builder.Append(EscapeMarkdownCell(string.Join("; ", GetCapabilityDiagnostics(capability))));
                builder.AppendLine(" |");
            }

            WordPreflightRepairHint[] repairHints = global::OfficeIMO.Internal.EnumCompat.GetValues<WordPreflightCapability>()
                .SelectMany(GetRepairHints)
                .GroupBy(hint => hint.Capability + "\u001f" + hint.FeatureName + "\u001f" + hint.Action,
                    StringComparer.Ordinal)
                .Select(group => group.First())
                .ToArray();
            if (repairHints.Length > 0) {
                builder.AppendLine();
                builder.AppendLine("## Repair And Routing Hints");
                builder.AppendLine();
                builder.AppendLine("| Capability | Feature | Action | API | Details |");
                builder.AppendLine("| --- | --- | --- | --- | --- |");
                foreach (WordPreflightRepairHint hint in repairHints) {
                    builder.Append("| ");
                    builder.Append(hint.Capability);
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.FeatureName));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.Action));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.Command ?? string.Empty));
                    builder.Append(" | ");
                    builder.Append(EscapeMarkdownCell(hint.Details ?? string.Empty));
                    builder.AppendLine(" |");
                }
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

        private static void ThrowBlockedFeatures(string message, IEnumerable<WordFeatureFinding> findings) {
            var formatted = findings
                .OrderBy(feature => feature.Name, StringComparer.OrdinalIgnoreCase)
                .Select(FormatBlockedFeature)
                .ToArray();
            throw new InvalidOperationException(message + ": " + string.Join(", ", formatted));
        }

        private static string FormatBlockedFeature(WordFeatureFinding feature) {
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
    /// One feature discovered in a document.
    /// </summary>
    public sealed class WordFeatureFinding {
        internal WordFeatureFinding(string category, string name, OfficeFeatureSupportLevel supportLevel, int count, string? scope, string note,
            IReadOnlyList<string>? details = null) {
            Category = string.IsNullOrWhiteSpace(category) ? throw new ArgumentNullException(nameof(category)) : category;
            Name = string.IsNullOrWhiteSpace(name) ? throw new ArgumentNullException(nameof(name)) : name;
            SupportLevel = supportLevel;
            Count = count;
            Scope = string.IsNullOrWhiteSpace(scope) ? null : scope;
            Note = string.IsNullOrWhiteSpace(note) ? string.Empty : note;
            Details = details ?? Array.Empty<string>();
        }

        /// <summary>
        /// Broad feature area, for example content, collaboration, or compatibility.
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
        /// Optional document or package scope.
        /// </summary>
        public string? Scope { get; }

        /// <summary>
        /// Short explanation of what OfficeIMO can do with this feature today.
        /// </summary>
        public string Note { get; }

        /// <summary>
        /// Optional package, relationship, or document details that explain where the feature was found.
        /// </summary>
        public IReadOnlyList<string> Details { get; }
    }

    public partial class WordDocument {
        /// <summary>
        /// Inspects document features and reports which ones OfficeIMO can edit, partially edit, preserve, or does not support yet.
        /// </summary>
        public WordFeatureReport InspectFeatures() {
            var features = new List<WordFeatureFinding>();
            // Some public content collections still enter the compatibility layer. Read those before
            // retaining any package part handles so all package facts come from the same document state.
            int paragraphs = Paragraphs.Count;
            int tables = TablesIncludingNestedTables.Count;
            int sections = Sections.Count;
            int images = Images.Count;
            int fields = Fields.Count;
            int bookmarks = Bookmarks.Count;
            int variables = DocumentVariables.Count;
            int bibliography = BibliographySources.Count;
            int footnotes = FootNotes.Count;
            int endnotes = EndNotes.Count;
            int contentControls = StructuredDocumentTags.Count;
            int textBoxes = TextBoxes.Count;
            int shapes = Shapes.Count;
            int charts = Charts.Count;
            int smartArt = SmartArts.Count;
            int equations = Equations.Count;

            WordPartView mainPart = WordPackageView.For(this).Main ?? throw new InvalidOperationException("MainDocumentPart is missing.");
            OfficeXmlNode document = mainPart.RootNamed(WordXml.W, "document");
            if (document.IsNone) throw new InvalidOperationException("Document is missing.");
            var allParts = EnumerateFeatureParts(mainPart);
            var bibliographyDetails = DescribeBibliographyParts(allParts);

            Add(features, "Content", "Paragraphs", OfficeFeatureSupportLevel.Editable, paragraphs, null,
                "Paragraphs, runs, common formatting, styles, lists, bookmarks, fields, and hyperlinks can be authored and inspected.");
            Add(features, "Content", "Tables", OfficeFeatureSupportLevel.Editable, tables, null,
                "Tables, rows, cells, borders, widths, merges, and nested table structures can be authored and inspected.");
            Add(features, "Content", "Sections", OfficeFeatureSupportLevel.Editable, sections, null,
                "Sections, page settings, margins, columns, headers, and footers can be authored and inspected.");
            Add(features, "Media", "Images", OfficeFeatureSupportLevel.PartiallyEditable, images, null,
                "Images can be inserted and inspected in common document/header/footer scenarios; advanced drawing behaviors remain partial.");
            IReadOnlyList<WordFieldInfo> fieldInventory = InspectFields();
            WordReviewInfo reviewInfo = InspectReview();
            Add(features, "Content", "Fields", OfficeFeatureSupportLevel.PartiallyEditable, Math.Max(fields, fieldInventory.Count), null,
                "Common field codes can be authored, updated, and inventoried with InspectFields(); full Word field evaluation remains partial.",
                DescribeFieldInventory(fieldInventory));
            Add(features, "Content", "Bookmarks", OfficeFeatureSupportLevel.Editable, bookmarks, null,
                "Bookmarks can be authored, inspected, and used as hyperlink anchors.");
            Add(features, "Content", "Document variables", OfficeFeatureSupportLevel.Editable, variables, null,
                "Document variables can be authored, inspected, updated, and removed.");
            Add(features, "References", "Bibliography sources", OfficeFeatureSupportLevel.Editable, Math.Max(bibliography, bibliographyDetails.Count), null,
                "Bibliography sources can be authored, loaded, and used by citation and bibliography fields.",
                bibliographyDetails);
            var references = WordFieldInventory.EnumerateFieldContent(document.WChild("body"))
                .Where(node => node.NamespaceId == WordXml.W && node.LocalName is "footnoteReference" or "endnoteReference")
                .ToLookup(node => node.LocalName, StringComparer.Ordinal);
            var footnoteReferences = references["footnoteReference"];
            var endnoteReferences = references["endnoteReference"];
            int footnoteReferenceCount = footnoteReferences.Count();
            int endnoteReferenceCount = endnoteReferences.Count();
            int footnoteDefinitions = CountNoteDefinitions(mainPart, WordPackageView.FootnotesRelationshipType, "footnotes", "footnote");
            int endnoteDefinitions = CountNoteDefinitions(mainPart, WordPackageView.EndnotesRelationshipType, "endnotes", "endnote");
            int repeatedFootnoteReferences = footnoteReferenceCount - CountDistinctNoteIds(footnoteReferences);
            int repeatedEndnoteReferences = endnoteReferenceCount - CountDistinctNoteIds(endnoteReferences);
            Add(features, "Content", "Footnotes", OfficeFeatureSupportLevel.PartiallyEditable,
                Math.Max(Math.Max(footnotes, footnoteReferenceCount),
                    footnoteDefinitions + repeatedFootnoteReferences), null,
                "Footnotes can be authored, inspected, and removed; advanced note numbering and cross-format workflows remain partial.");
            Add(features, "Content", "Endnotes", OfficeFeatureSupportLevel.PartiallyEditable,
                Math.Max(Math.Max(endnotes, endnoteReferenceCount),
                    endnoteDefinitions + repeatedEndnoteReferences), null,
                "Endnotes can be authored, inspected, and removed; advanced note numbering and cross-format workflows remain partial.");
            Add(features, "Content", "External hyperlinks", OfficeFeatureSupportLevel.PartiallyEditable, CountExternalHyperlinks(allParts), null,
                "External hyperlinks can be authored and edited; the report exposes external relationships for round-trip review.",
                DescribeExternalRelationships(allParts));
            Add(features, "Content", "Content controls", OfficeFeatureSupportLevel.PartiallyEditable, contentControls, null,
                "Common content controls such as check boxes, combo boxes, dropdown lists, date pickers, picture controls, and repeating sections are editable; the full SDT surface remains partial.");
            Add(features, "Content", "Text boxes", OfficeFeatureSupportLevel.PartiallyEditable, textBoxes, null,
                "Text boxes can be authored and inspected in common scenarios; advanced layout behaviors remain partial.");
            Add(features, "Content", "Shapes", OfficeFeatureSupportLevel.PartiallyEditable, shapes, null,
                "Basic shapes can be authored and inspected; complex drawing behaviors remain partial.");
            var chartDetails = DescribePartsByRelationship(allParts, WordXmlRelationshipPrefix + "chart");
            Add(features, "Visualization", "Charts", OfficeFeatureSupportLevel.PartiallyEditable, Math.Max(charts, chartDetails.Count), null,
                "Common chart authoring is supported; advanced chart editing remains partial.",
                chartDetails);
            var smartArtDataDetails = DescribePartsByRelationship(allParts, WordXmlRelationshipPrefix + "diagramData");
            var smartArtDetails = DescribeDiagramParts(allParts);
            Add(features, "Visualization", "SmartArt", OfficeFeatureSupportLevel.Preserved, Math.Max(smartArt, smartArtDataDetails.Count), null,
                "SmartArt diagrams are detected with related diagram package parts and should be treated as preserve-only advanced drawing content.",
                smartArtDetails);
            var equationDetails = DescribeElementsByLocalName(allParts, "oMath");
            Add(features, "Math", "Equations", OfficeFeatureSupportLevel.PartiallyEditable, Math.Max(equations, CountElementsByLocalName(allParts, "oMath")), null,
                "Equations can be discovered across document parts; rich equation authoring and editing remains partial.",
                equationDetails);
            Add(features, "Review", "Comments", OfficeFeatureSupportLevel.PartiallyEditable, reviewInfo.CommentCount, null,
                "Comments, replies, resolved state, target text, and authors can be inspected through InspectReview(); edit operations remain partial.",
                DescribeReviewComments(reviewInfo));

            Add(features, "Review", "Revisions", OfficeFeatureSupportLevel.PartiallyEditable, reviewInfo.RevisionCount, null,
                "Inserted, deleted, move, and common formatting revisions can be inspected through InspectReview(); accept/reject operations remain broader but less granular.",
                DescribeReviewRevisions(reviewInfo));

            int protectionCount = CountDescendantsByLocalName(mainPart.FirstPart(WordPackageView.SettingsRelationshipType)?.RootNamed(WordXml.W, "settings") ?? default, "documentProtection");
            Add(features, "Protection", "Document protection", OfficeFeatureSupportLevel.PartiallyEditable, protectionCount, null,
                "Document protection metadata can be inspected through settings; complete protection workflows remain partial.");

            var vbaDetails = DescribePartsByUriOrContentType(allParts, "vbaProject");
            var legacyDocPreservedDetails = LegacyDocPreservedFeatures
                .Select(feature => $"{feature.Kind}: {feature.DetailCode}")
                .ToArray();
            var legacyDocCompoundDetails = LegacyDocCompoundFeatures
                .Select(feature => $"{feature.Kind}: {feature.DetailCode}; Entry={feature.EntryPath ?? string.Empty}; Entries={feature.EntryCount}; Bytes={feature.TotalBytes}")
                .ToArray();
            var altChunkDetails = DescribePartsByRelationship(allParts, WordXmlRelationshipPrefix + "aFChunk");
            var externalImageDetails = DescribeExternalRelationshipsByType(allParts, "relationships/image");
            var attachedTemplateDetails = DescribeExternalRelationshipsByType(allParts, "attachedTemplate");
            var contentControlDataBindingDetails = DescribeContentControlDataBindings(allParts);
            var glossaryDetails = DescribePartsByUriOrContentType(allParts, "glossary");
            var modernCommentDetails = DescribePartsByUriOrContentType(allParts, "commentsExtended")
                .Concat(DescribePartsByUriOrContentType(allParts, "commentsIds"))
                .Concat(DescribePartsByUriOrContentType(allParts, "people"))
                .Concat(reviewInfo.UnsupportedMetadata)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            var webExtensionDetails = DescribePartsByUriOrContentType(allParts, "webextension")
                .Concat(DescribePartsByUriOrContentType(allParts, "taskpane"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            var embeddedPackageDetails = DescribePartsByRelationship(allParts, WordXmlRelationshipPrefix + "package")
                .Concat(DescribePartsByUri(allParts, "/embeddings/"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            var activeXControlDetails = DescribePartsByUriOrContentType(allParts, "activeX")
                .Concat(DescribeExternalRelationshipsByType(allParts, "activeX"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
            var customXmlDetails = DescribePartsByUri(allParts, "/customXml/");
            WordSignatureInfo signatureInfo = InspectSignatures();

            Add(features, "Compatibility", "Alternative format imports", OfficeFeatureSupportLevel.PartiallyEditable, altChunkDetails.Count, null,
                "Alternative-format imports can be authored, extracted, and removed through embedded document APIs; imported content remains package-backed until Word processes it.",
                altChunkDetails);
            Add(features, "Media", "External linked images", OfficeFeatureSupportLevel.PartiallyEditable, externalImageDetails.Count, null,
                "Externally linked images can be authored, inspected, and removed; extracting or saving image bytes requires embedded image data.",
                externalImageDetails);
            Add(features, "Compatibility", "Attached templates", OfficeFeatureSupportLevel.Preserved, attachedTemplateDetails.Count, null,
                "Attached template relationships are detected as preserve-only package metadata before edit-heavy workflows.",
                attachedTemplateDetails);
            Add(features, "Compatibility", "Legacy DOC preserved metadata", OfficeFeatureSupportLevel.Preserved, legacyDocPreservedDetails.Length, "Legacy DOC",
                "Legacy binary DOC picture and revision-tracking indicators are detected as preserve-only import metadata.",
                legacyDocPreservedDetails);
            Add(features, "Compatibility", "Legacy DOC compound storage", OfficeFeatureSupportLevel.Preserved, legacyDocCompoundDetails.Length, "Legacy DOC",
                "Legacy binary DOC compound storage such as macros, embedded objects, ActiveX controls, embedded packages, and binary payload streams is detected as preserve-only import metadata.",
                legacyDocCompoundDetails);
            Add(features, "Content", "Content-control data bindings", OfficeFeatureSupportLevel.PartiallyEditable, contentControlDataBindingDetails.Count, null,
                "Bound content controls can be refreshed from backing Custom XML or filled from supplied values with backing XML updates; broader SDT mapping workflows remain partial.",
                contentControlDataBindingDetails);
            Add(features, "Compatibility", "Building blocks and glossary", OfficeFeatureSupportLevel.Preserved, glossaryDetails.Count, null,
                "Glossary/building-block package parts are detected as preserve-only document metadata.",
                glossaryDetails);
            Add(features, "Review", "Modern comment metadata", OfficeFeatureSupportLevel.Preserved, modernCommentDetails.Count, null,
                "Modern threaded/resolved comment metadata is detected as preserve-only review metadata.",
                modernCommentDetails);
            Add(features, "Compatibility", "Web extensions and task panes", OfficeFeatureSupportLevel.Preserved, webExtensionDetails.Count, null,
                "Office add-in and task-pane package metadata is detected as preserve-only advanced content.",
                webExtensionDetails);
            Add(features, "Compatibility", "Embedded packages", OfficeFeatureSupportLevel.PartiallyEditable, embeddedPackageDetails.Count, null,
                "Embedded package and OLE payloads can be inventoried, hash-checked, extracted with byte limits, replaced, and removed; authoring remains available through the embedded-object API.",
                embeddedPackageDetails);
            Add(features, "Compatibility", "ActiveX controls", OfficeFeatureSupportLevel.Preserved, activeXControlDetails.Count, null,
                "ActiveX control package metadata is detected as preserve-only advanced document content.",
                activeXControlDetails);
            Add(features, "Compatibility", "VBA macros", OfficeFeatureSupportLevel.PartiallyEditable, vbaDetails.Count, null,
                "VBA projects can be attached, hash-checked, extracted with byte limits, enumerated, and removed; legacy, agile, and V3 signatures can be created and content-validated through the cross-platform managed workflow. OfficeIMO does not execute VBA or edit VBA source.",
                vbaDetails);
            Add(features, "Compatibility", "Custom XML parts", OfficeFeatureSupportLevel.Preserved, customXmlDetails.Count, null,
                "Custom XML parts are preserve-only package metadata.",
                customXmlDetails);
            Add(features, "Compatibility", "Digital signatures", OfficeFeatureSupportLevel.PartiallyEditable, signatureInfo.FindingCount, null,
                "OPC package and VBA macro-project signatures can be inspected without cryptographic dependencies and validated or created through an explicit OfficeIMO.Security provider; mutating a signed document still requires an explicit signature-invalidation policy.",
                signatureInfo.Details.Concat(signatureInfo.UnsupportedDetails).Distinct(StringComparer.OrdinalIgnoreCase).ToArray());

            return new WordFeatureReport(features);
        }

        private static void Add(List<WordFeatureFinding> features, string category, string name, OfficeFeatureSupportLevel supportLevel, int count,
            string? scope, string note, IReadOnlyList<string>? details = null) {
            if (count <= 0 && supportLevel != OfficeFeatureSupportLevel.Editable) {
                return;
            }

            features.Add(new WordFeatureFinding(category, name, supportLevel, count, scope, note, details));
        }

        private const string WordXmlRelationshipPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;

        private sealed class FeaturePart {
            internal FeaturePart(WordPartView part, string relationshipType) {
                Part = part;
                RelationshipType = relationshipType;
            }

            internal WordPartView Part { get; }
            internal string RelationshipType { get; }
            internal string PartName => Part.PartName;
            internal string ContentType => Part.ContentType ?? string.Empty;
        }

        private static List<FeaturePart> EnumerateFeatureParts(WordPartView main) {
            var parts = new List<FeaturePart>();
            var pending = new Stack<FeaturePart>();
            var visited = new HashSet<WordPartView>();
            pending.Push(new FeaturePart(main, WordXmlRelationshipPrefix + "officeDocument"));
            while (pending.Count != 0) {
                FeaturePart entry = pending.Pop();
                if (!visited.Add(entry.Part)) continue;
                parts.Add(entry);
                IReadOnlyList<WordPartRelationship> relationships = entry.Part.Relationships;
                for (int index = relationships.Count - 1; index >= 0; index--) {
                    WordPartRelationship relationship = relationships[index];
                    if (relationship.IsExternal) continue;
                    WordPartView? child = entry.Part.GetPartById(relationship.Id);
                    if (child != null && !visited.Contains(child)) pending.Push(new FeaturePart(child, relationship.Type));
                }
            }
            return parts;
        }

        private static int CountExternalHyperlinks(IEnumerable<FeaturePart> parts) => parts.Sum(entry =>
            entry.Part.Relationships.Count(relationship => relationship.IsExternal &&
                relationship.Type == WordPackageView.HyperlinkRelationshipType));

        private static int CountNoteDefinitions(WordPartView main, string relationshipType, string rootName, string noteName) {
            OfficeXmlNode root = main.FirstPart(relationshipType)?.RootNamed(WordXml.W, rootName) ?? default;
            return root.WElements(noteName).Count(note => note.WAttr("type") is not ("separator" or "continuationSeparator"));
        }

        private static List<string> DescribePartsByUri(IEnumerable<FeaturePart> parts, string uriFragment) {
            return parts
                .Where(part => part.PartName.IndexOf(uriFragment, StringComparison.OrdinalIgnoreCase) >= 0)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribePartsByUriOrContentType(IEnumerable<FeaturePart> parts, string fragment) {
            return parts
                .Where(part =>
                    part.PartName.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0
                    || part.ContentType.IndexOf(fragment, StringComparison.OrdinalIgnoreCase) >= 0)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribePartsByRelationship(IEnumerable<FeaturePart> parts, params string[] types) {
            return parts
                .Where(part => types.Contains(part.RelationshipType, StringComparer.Ordinal))
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribeDiagramParts(IEnumerable<FeaturePart> parts) =>
            DescribePartsByRelationship(parts, WordXmlRelationshipPrefix + "diagramData", WordXmlRelationshipPrefix + "diagramLayout",
                WordXmlRelationshipPrefix + "diagramColors", WordXmlRelationshipPrefix + "diagramQuickStyle",
                "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing");

        private static List<string> DescribeFieldInventory(IReadOnlyList<WordFieldInfo> fields) {
            if (fields.Count == 0) {
                return new List<string>();
            }

            var refreshableFields = fields
                .Where(field => field.FieldType != null && IsDeterministicFieldRefreshCandidate(field.FieldType.Value))
                .ToArray();
            var queuedOrManualFields = fields
                .Where(field => field.FieldType != null && IsQueuedOrManualFieldRefresh(field.FieldType.Value))
                .ToArray();
            var knownUnsupportedFields = fields
                .Where(field =>
                    field.FieldType != null
                    && !IsDeterministicFieldRefreshCandidate(field.FieldType.Value)
                    && !IsQueuedOrManualFieldRefresh(field.FieldType.Value))
                .ToArray();

            var details = new List<string> {
                $"Simple fields: {fields.Count(field => field.Representation == WordFieldRepresentation.Simple)}",
                $"Complex fields: {fields.Count(field => field.Representation == WordFieldRepresentation.Complex)}",
                $"Deterministic refresh candidates: {refreshableFields.Length}"
            };

            AddGroupedFieldTypes(details, "Refreshable field types", refreshableFields);
            AddGroupedFieldTypes(details, "Queued/manual refresh fields", queuedOrManualFields);
            AddGroupedFieldTypes(details, "Known unsupported refresh fields", knownUnsupportedFields);

            string locations = string.Join(", ",
                fields
                    .GroupBy(field => field.LocationKind)
                    .OrderBy(group => group.Key.ToString(), StringComparer.Ordinal)
                    .Select(group => $"{group.Key}: {group.Count()}"));
            if (!string.IsNullOrWhiteSpace(locations)) {
                details.Add("Locations: " + locations);
            }

            string parsedTypes = string.Join(", ",
                fields
                    .Where(field => field.FieldType != null)
                    .Select(field => field.FieldType!.Value.ToString())
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(value => value, StringComparer.OrdinalIgnoreCase));
            if (!string.IsNullOrWhiteSpace(parsedTypes)) {
                details.Add("Parsed field types: " + parsedTypes);
            }

            int unsupportedCount = fields.Count(field => field.UnsupportedParseDetails.Count > 0);
            if (unsupportedCount > 0) {
                details.Add($"Field parser diagnostics: {unsupportedCount}");
            }

            int dirtyCount = fields.Count(field => field.IsDirty);
            if (dirtyCount > 0) {
                details.Add($"Dirty fields: {dirtyCount}");
            }

            int lockedCount = fields.Count(field => field.IsLocked);
            if (lockedCount > 0) {
                details.Add($"Locked fields: {lockedCount}");
            }

            var containerDetails = new[] {
                new { Name = "tables", Count = fields.Count(field => field.IsInTable) },
                new { Name = "content controls", Count = fields.Count(field => field.IsInContentControl) },
                new { Name = "text boxes", Count = fields.Count(field => field.IsInTextBox) }
            }
                .Where(item => item.Count > 0)
                .Select(item => $"{item.Name}: {item.Count}")
                .ToArray();
            if (containerDetails.Length > 0) {
                details.Add("Container fields: " + string.Join(", ", containerDetails));
            }

            return details;
        }

        private static void AddGroupedFieldTypes(List<string> details, string label, IReadOnlyList<WordFieldInfo> fields) {
            if (fields.Count == 0) {
                return;
            }

            string grouped = string.Join(", ",
                fields
                    .Where(field => field.FieldType != null)
                    .GroupBy(field => field.FieldType!.Value)
                    .OrderBy(group => group.Key.ToString(), StringComparer.Ordinal)
                    .Select(group => $"{group.Key}: {group.Count()}"));
            if (!string.IsNullOrWhiteSpace(grouped)) {
                details.Add(label + ": " + grouped);
            }
        }

        private static bool IsDeterministicFieldRefreshCandidate(WordFieldType fieldType) {
            switch (fieldType) {
                case WordFieldType.Author:
                case WordFieldType.Comments:
                case WordFieldType.CreateDate:
                case WordFieldType.Date:
                case WordFieldType.DocProperty:
                case WordFieldType.DocVariable:
                case WordFieldType.FileName:
                case WordFieldType.FileSize:
                case WordFieldType.Formula:
                case WordFieldType.Info:
                case WordFieldType.Keywords:
                case WordFieldType.LastSavedBy:
                case WordFieldType.NumChars:
                case WordFieldType.NumPages:
                case WordFieldType.NumWords:
                case WordFieldType.Page:
                case WordFieldType.PageRef:
                case WordFieldType.PrintDate:
                case WordFieldType.Quote:
                case WordFieldType.Ref:
                case WordFieldType.RevNum:
                case WordFieldType.SaveDate:
                case WordFieldType.Section:
                case WordFieldType.SectionPages:
                case WordFieldType.Seq:
                case WordFieldType.Subject:
                case WordFieldType.Time:
                case WordFieldType.Title:
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsQueuedOrManualFieldRefresh(WordFieldType fieldType) {
            switch (fieldType) {
                case WordFieldType.Index:
                case WordFieldType.TC:
                case WordFieldType.TOC:
                case WordFieldType.XE:
                    return true;
                default:
                    return false;
            }
        }

        private static List<string> DescribeReviewComments(WordReviewInfo reviewInfo) {
            if (reviewInfo.CommentCount == 0) {
                return new List<string>();
            }

            var details = new List<string> {
                $"Replies: {reviewInfo.ReplyCount}",
                $"Resolved: {reviewInfo.ResolvedCommentCount}",
                $"Known unresolved: {reviewInfo.UnresolvedCommentCount}"
            };

            string authors = string.Join(", ",
                reviewInfo.Comments
                    .Select(comment => comment.Author)
                    .Where(author => !string.IsNullOrWhiteSpace(author))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(author => author, StringComparer.OrdinalIgnoreCase));
            if (!string.IsNullOrWhiteSpace(authors)) {
                details.Add("Authors: " + authors);
            }

            string locations = string.Join(", ",
                reviewInfo.Comments
                    .Where(comment => comment.TargetLocationKind != null)
                    .GroupBy(comment => comment.TargetLocationKind!.Value)
                    .OrderBy(group => group.Key.ToString(), StringComparer.Ordinal)
                    .Select(group => $"{group.Key}: {group.Count()}"));
            if (!string.IsNullOrWhiteSpace(locations)) {
                details.Add("Locations: " + locations);
            }

            return details;
        }

        private static List<string> DescribeReviewRevisions(WordReviewInfo reviewInfo) {
            if (reviewInfo.RevisionCount == 0) {
                return new List<string>();
            }

            var details = new List<string>();
            string types = string.Join(", ",
                reviewInfo.Revisions
                    .GroupBy(revision => revision.RevisionType)
                    .OrderBy(group => group.Key.ToString(), StringComparer.Ordinal)
                    .Select(group => $"{group.Key}: {group.Count()}"));
            if (!string.IsNullOrWhiteSpace(types)) {
                details.Add("Types: " + types);
            }

            string authors = string.Join(", ",
                reviewInfo.Revisions
                    .Select(revision => revision.Author)
                    .Where(author => !string.IsNullOrWhiteSpace(author))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .OrderBy(author => author, StringComparer.OrdinalIgnoreCase));
            if (!string.IsNullOrWhiteSpace(authors)) {
                details.Add("Authors: " + authors);
            }

            string locations = string.Join(", ",
                reviewInfo.Revisions
                    .GroupBy(revision => revision.LocationKind)
                    .OrderBy(group => group.Key.ToString(), StringComparer.Ordinal)
                    .Select(group => $"{group.Key}: {group.Count()}"));
            if (!string.IsNullOrWhiteSpace(locations)) {
                details.Add("Locations: " + locations);
            }

            return details;
        }

        private static List<string> DescribeElementsByLocalName(IEnumerable<FeaturePart> parts, string localName) {
            return parts
                .Select(part => new {
                    Part = part,
                    Count = CountDescendantsByLocalName(part, localName)
                })
                .Where(item => item.Count > 0)
                .Select(item => $"{item.Part.PartName}: {item.Count} {localName} element(s)")
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static int CountElementsByLocalName(IEnumerable<FeaturePart> parts, string localName) {
            return parts.Sum(part => CountDescendantsByLocalName(part, localName));
        }

        private static List<string> DescribeBibliographyParts(IEnumerable<FeaturePart> parts) {
            return parts
                .Where(IsBibliographyPart)
                .Select(DescribePart)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static bool IsBibliographyPart(FeaturePart part) {
            if (part.PartName.IndexOf("bibliography", StringComparison.OrdinalIgnoreCase) >= 0
                || part.ContentType.IndexOf("bibliography", StringComparison.OrdinalIgnoreCase) >= 0) {
                return true;
            }

            if (part.RelationshipType != WordXmlRelationshipPrefix + "customXml") return false;
            try {
                using Stream stream = part.Part.OpenRead();
                XDocument document = XDocument.Load(stream);
                XElement? root = document.Root;
                return root != null
                    && string.Equals(root.Name.LocalName, "Sources", StringComparison.OrdinalIgnoreCase)
                    && root.Name.NamespaceName.IndexOf("bibliography", StringComparison.OrdinalIgnoreCase) >= 0;
            } catch (System.Xml.XmlException) {
                return false;
            }
        }

        private static List<string> DescribeContentControlDataBindings(IEnumerable<FeaturePart> parts) {
            return parts
                .SelectMany(part => WordFieldInventory.EnumerateFieldContent(ReadFeatureMarkup(part))
                    .Where(binding => binding.Is(WordXml.W, "dataBinding") && binding.Parent.Is(WordXml.W, "sdtPr"))
                    .Select(binding => DescribeContentControlDataBinding(part, binding)))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static string DescribeContentControlDataBinding(FeaturePart part, OfficeXmlNode binding) {
            string storeItemId = binding.WAttr("storeItemID") ?? "(no store item id)";
            string xpath = binding.WAttr("xpath") ?? "(no xpath)";
            return $"{part.PartName}: storeItemId={storeItemId}, xpath={xpath}";
        }

        private static List<string> DescribeExternalRelationships(IEnumerable<FeaturePart> parts) {
            return parts
                .SelectMany(entry => entry.Part.Relationships.Where(relationship => relationship.IsExternal)
                    .Select(relationship => $"{entry.PartName}: {relationship.Id} -> {WordPackageView.UriText(relationship.Target ?? string.Empty)}"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static List<string> DescribeExternalRelationshipsByType(IEnumerable<FeaturePart> parts, string relationshipTypeFragment) {
            return parts
                .SelectMany(entry => entry.Part.Relationships
                    .Where(relationship => relationship.IsExternal && relationship.Type != WordPackageView.HyperlinkRelationshipType &&
                        relationship.Type.IndexOf(relationshipTypeFragment, StringComparison.OrdinalIgnoreCase) >= 0)
                    .Select(relationship => $"{entry.PartName}: {relationship.Id} ({relationship.Type}) -> {WordPackageView.UriText(relationship.Target ?? string.Empty)}"))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(detail => detail, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static string DescribePart(FeaturePart part) => $"{part.PartName} ({part.ContentType})";

        private static OfficeXmlNode ReadFeatureMarkup(FeaturePart entry) {
            // Custom XML and imported or embedded payloads are opaque to feature inspection.
            if (entry.RelationshipType is WordXmlRelationshipPrefix + "customXml" or WordXmlRelationshipPrefix + "aFChunk"
                or WordXmlRelationshipPrefix + "package" or WordXmlRelationshipPrefix + "oleObject") return default;
            return entry.ContentType.EndsWith("+xml", StringComparison.OrdinalIgnoreCase) ? entry.Part.Root : default;
        }

        private static int CountDescendantsByLocalName(FeaturePart part, string localName) =>
            CountDescendantsByLocalName(ReadFeatureMarkup(part), localName);

        private static int CountDescendantsByLocalName(OfficeXmlNode root, string localName) =>
            WordFieldInventory.EnumerateFieldContent(root)
                .Count(element => string.Equals(element.LocalName, localName, StringComparison.OrdinalIgnoreCase));

        private static int CountDistinctNoteIds(IEnumerable<OfficeXmlNode> references) {
            var ids = new HashSet<long>();
            foreach (OfficeXmlNode reference in references) {
                string? id = reference.WAttr("id");
                if (id != null) ids.Add(System.Xml.XmlConvert.ToInt64(id));
            }
            return ids.Count;
        }
    }
}
