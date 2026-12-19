using OfficeIMO;
using OfficeIMO.Core.Internal;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Opml;

[PowerForge.Fluent.Fluent]
public sealed partial class OpmlDocument {
    /// <summary>Converts this document to the shared recursive document model.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="OpmlConversionReport"/>, also when nothing was lost and before a refused loss throws.</remarks>
    public OfficeDocumentModel ToOfficeDocumentModel(OpmlConversionOptions? options = null, CancellationToken cancellationToken = default) {
        (OfficeDocumentModel model, OpmlConversionReport report) = ProjectOfficeDocumentModel(options, cancellationToken);
        return OpmlConversionDelivery.Complete(options, model, report);
    }

    private (OfficeDocumentModel Model, OpmlConversionReport Report) ProjectOfficeDocumentModel(OpmlConversionOptions? options, CancellationToken cancellationToken) {
        options ??= new OpmlConversionOptions();
        options.Validate();
        string? sourcePath = options.SourcePath;
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new OpmlDiagnosticCollector(options.MaxDetailedDiagnosticsPerCode);
        var blocks = new List<OfficeDocumentModelBlock>();
        var links = new List<OfficeDocumentModelLink>();
        int blockIndex = 0;

        OfficeDocumentModelNode Convert(OpmlOutline outline, int level, string parentPath) {
            cancellationToken.ThrowIfCancellationRequested();
            if (level > options.MaxStructureDepth) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Opml, "MaxStructureDepth", options.MaxStructureDepth, message: $"The OPML shared-model projection exceeds MaxStructureDepth ({options.MaxStructureDepth}).");
            }
            if (blockIndex >= options.MaxStructureNodes) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Opml, "MaxStructureNodes", options.MaxStructureNodes, message: $"The OPML shared-model projection exceeds MaxStructureNodes ({options.MaxStructureNodes}).");
            }
            string headingPath = OfficeDocumentHeadingPath.Append(parentPath, outline.Text, " / ");
            var attributes = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XAttribute attribute in outline.Element.Attributes()) {
                cancellationToken.ThrowIfCancellationRequested();
                attributes.Add(attribute.Name.ToString(), attribute.Value);
            }
            int nodeIndex = blockIndex++;
            blocks.Add(new OfficeDocumentModelBlock {
                Id = "outline-" + nodeIndex,
                Kind = "outline",
                Text = outline.Text,
                Level = level,
                Location = new OfficeDocumentModelLocation { Path = sourcePath, BlockIndex = nodeIndex, HeadingPath = headingPath }
            });
            AddLink(outline.Url, "url");
            AddLink(outline.XmlUrl, "subscription");
            AddLink(outline.HtmlUrl, "html");
            if (HasExtensionElement(outline.Element)) {
                diagnostics.Add(new OpmlDiagnostic("OPML200", OfficeDiagnosticSeverity.Warning,
                    "An outline extension element remains in native OPML but is not represented by the shared outline model.", headingPath));
            }
            var children = new List<OfficeDocumentModelNode>();
            foreach (XElement child in outline.Element.Elements("outline")) {
                cancellationToken.ThrowIfCancellationRequested();
                children.Add(Convert(new OpmlOutline(this, child), level + 1, headingPath));
            }
            return new OfficeDocumentModelNode {
                Id = "outline-" + nodeIndex,
                Kind = "outline",
                Text = outline.Text,
                Level = level,
                Attributes = attributes,
                Children = children,
                Location = new OfficeDocumentModelLocation { Path = sourcePath, HeadingPath = headingPath }
            };

            void AddLink(string? uri, string kind) {
                if (string.IsNullOrWhiteSpace(uri)) return;
                links.Add(new OfficeDocumentModelLink {
                    Id = "opml-link-" + nodeIndex + "-" + kind,
                    Kind = kind,
                    Uri = uri,
                    Text = outline.Text,
                    Location = new OfficeDocumentModelLocation {
                        Path = sourcePath,
                        BlockIndex = nodeIndex,
                        HeadingPath = headingPath,
                        BlockAnchor = BuildProjectedLinkBaseline(kind, outline.Text, uri)
                    }
                });
            }
        }

        bool HasExtensionElement(XElement outlineElement) {
            foreach (XElement element in outlineElement.Elements()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (element.Name != "outline") return true;
            }
            return false;
        }

        IReadOnlyList<OfficeDocumentModelNode> ConvertRoots() {
            var roots = new List<OfficeDocumentModelNode>();
            foreach (XElement outline in BodyElement.Elements("outline")) {
                cancellationToken.ThrowIfCancellationRequested();
                roots.Add(Convert(new OpmlOutline(this, outline), 1, string.Empty));
            }
            return roots;
        }

        var model = new OfficeDocumentModel {
            Format = OfficeDocumentFormat.Opml,
            Source = new OfficeDocumentModelSource { Path = sourcePath, Title = Head.Title, Author = Head.OwnerName },
            CapabilitiesUsed = new[] { "opml.outlines", "opml.attributes", "opml.nesting" },
            Metadata = BuildMetadata(diagnostics, cancellationToken),
            Structure = ConvertRoots(),
            Blocks = blocks,
            Links = links
        };
        return (model, new OpmlConversionReport(diagnostics.ToArray()));
    }

    /// <summary>Creates OPML from the recursive portion of the shared document model.</summary>
    internal static (OpmlDocument Document, OpmlConversionReport Report) FromOfficeDocumentModel(
        OfficeDocumentModel model,
        OpmlConversionOptions? options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(model);
        options ??= new OpmlConversionOptions();
        options.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        OpmlVersion? version = options.Version;
        IReadOnlyList<OfficeDocumentModelNode> structureNodes = OfficeDocumentModelStructureTraversal.ValidateAndFlatten(
            model.Structure, options.MaxStructureDepth, options.MaxStructureNodes);
        ILookup<string, OfficeDocumentModelNode> structureNodesById = structureNodes
            .Where(node => !string.IsNullOrEmpty(node.Id)).ToLookup(node => node.Id, StringComparer.Ordinal);
        Dictionary<OfficeDocumentModelNode, OfficeDocumentModelBlock>? textProjectionBlocks = null;
        var diagnostics = new OpmlDiagnosticCollector(options.MaxDetailedDiagnosticsPerCode);
        string? sourceVersion = model.Metadata.FirstOrDefault(entry => entry.Category == "opml" && entry.Name == "version")?.Value;
        bool sourceVersionIsSupported = sourceVersion == null || sourceVersion == "1.0" || sourceVersion == "1.1" || sourceVersion == "2.0";
        OpmlVersion inferredVersion = sourceVersion == "1.0" || sourceVersion == "1.1" ? OpmlVersion.Opml10 : OpmlVersion.Opml20;
        OpmlVersion selectedVersion = version ?? inferredVersion;
        OpmlDocument document = Create(new OpmlCreateOptions { Version = selectedVersion });
        int emittedOutlineCount = 0;
        if (version == null && sourceVersion == "1.1") document.DeclaredVersion = "1.1";
        if (!sourceVersionIsSupported) {
            diagnostics.Add(new OpmlDiagnostic("OPML105", OfficeDiagnosticSeverity.Warning,
                $"The unsupported source OPML version '{sourceVersion}' was normalized to '{document.DeclaredVersion}'."));
        }
        if (version.HasValue && sourceVersion != null && selectedVersion != inferredVersion) {
            diagnostics.Add(new OpmlDiagnostic("OPML103", OfficeDiagnosticSeverity.Warning,
                $"The source OPML profile '{sourceVersion}' was changed to '{document.DeclaredVersion}' by the requested conversion profile."));
        }
        OfficeDocumentModelMetadataEntry? titleMetadata = model.Metadata.FirstOrDefault(entry =>
            entry.Category == "opml.head" && entry.Name == "title");
        OfficeDocumentModelMetadataEntry? ownerMetadata = model.Metadata.FirstOrDefault(entry =>
            entry.Category == "opml.head" && entry.Name == "ownerName");
        document.Head.Title = ResolvePrimaryMetadata(model.Source.Title, titleMetadata);
        document.Head.OwnerName = ResolvePrimaryMetadata(model.Source.Author, ownerMetadata);
        ReportPrimaryMetadataConflict("title", model.Source.Title, titleMetadata);
        ReportPrimaryMetadataConflict("ownerName", model.Source.Author, ownerMetadata);
        if (!string.IsNullOrEmpty(model.Source.Subject)) {
            diagnostics.Add(new OpmlDiagnostic("OPML109", OfficeDiagnosticSeverity.Warning,
                "Shared Source.Subject metadata cannot be represented in OPML and was omitted."));
        }
        if (!string.IsNullOrEmpty(model.Source.Keywords)) {
            diagnostics.Add(new OpmlDiagnostic("OPML109", OfficeDiagnosticSeverity.Warning,
                "Shared Source.Keywords metadata cannot be represented in OPML and was omitted."));
        }
        ApplyPrimaryMetadataAttributes("title", titleMetadata);
        ApplyPrimaryMetadataAttributes("ownerName", ownerMetadata);

        void ReportPrimaryMetadataConflict(
            string elementName,
            string? sourceValue,
            OfficeDocumentModelMetadataEntry? metadata) {
            if (metadata == null || string.Equals(sourceValue, metadata.Value, StringComparison.Ordinal) ||
                sourceValue == null && !IsProjectedPrimaryMetadata(metadata)) return;
            diagnostics.Add(new OpmlDiagnostic("OPML110", OfficeDiagnosticSeverity.Warning,
                $"Shared Source and opml.head/{elementName} metadata contain conflicting values; the Source value took precedence.",
                "/opml/head/" + elementName));
        }

        string? ResolvePrimaryMetadata(string? sourceValue, OfficeDocumentModelMetadataEntry? metadata) {
            if (metadata == null) return sourceValue;
            if (sourceValue != null || IsProjectedPrimaryMetadata(metadata)) return sourceValue;
            return metadata.Value ?? string.Empty;
        }

        bool IsProjectedPrimaryMetadata(OfficeDocumentModelMetadataEntry metadata) =>
            model.Format == OfficeDocumentFormat.Opml &&
            metadata.Id.StartsWith("opml-head-", StringComparison.Ordinal);

        void ApplyPrimaryMetadataAttributes(string elementName, OfficeDocumentModelMetadataEntry? metadata) {
            if (metadata == null) return;
            XElement? element = document.HeadElement.Element(elementName);
            if (element != null) {
                foreach (KeyValuePair<string, string> attribute in metadata.Attributes) {
                    try {
                        element.SetAttributeValue(XName.Get(attribute.Key), attribute.Value);
                    } catch (Exception exception) when (exception is ArgumentException || exception is System.Xml.XmlException) {
                        diagnostics.Add(new OpmlDiagnostic("OPML102", OfficeDiagnosticSeverity.Warning,
                            $"Head metadata attribute '{attribute.Key}' could not be represented in OPML."));
                    }
                }
            }
        }
        bool primaryTitleConsumed = false;
        bool primaryOwnerConsumed = false;
        foreach (OfficeDocumentModelMetadataEntry metadata in model.Metadata.Where(entry => entry.Category == "opml.head")) {
            if (metadata.Name == "title" && !primaryTitleConsumed) {
                primaryTitleConsumed = true;
                continue;
            }
            if (metadata.Name == "ownerName" && !primaryOwnerConsumed) {
                primaryOwnerConsumed = true;
                continue;
            }
            try {
                XName name = XName.Get(metadata.Name);
                var element = new XElement(name, metadata.Value ?? string.Empty);
                foreach (KeyValuePair<string, string> attribute in metadata.Attributes) {
                    element.SetAttributeValue(XName.Get(attribute.Key), attribute.Value);
                }
                document.Head.InsertElement(element);
            } catch (Exception exception) when (exception is ArgumentException || exception is System.Xml.XmlException) {
                diagnostics.Add(new OpmlDiagnostic("OPML102", OfficeDiagnosticSeverity.Warning,
                    $"Head metadata '{metadata.Name}' could not be represented in OPML."));
            }
        }
        OfficeDocumentModelMetadataEntry? versionMetadata = model.Metadata.FirstOrDefault(entry =>
            entry.Category == "opml" && entry.Name == "version");
        foreach (OfficeDocumentModelMetadataEntry metadata in model.Metadata) {
            if (ReferenceEquals(metadata, versionMetadata) || metadata.Category == "opml.head") continue;
            diagnostics.Add(new OpmlDiagnostic("OPML109", OfficeDiagnosticSeverity.Warning,
                $"Shared metadata '{metadata.Category}/{metadata.Name}' cannot be represented in OPML and was omitted."));
        }

        OpmlOutline AddOutline(string text, OpmlOutline? parent = null) {
            if (emittedOutlineCount >= options.MaxStructureNodes) {
                throw OutlineLimitExceeded();
            }
            emittedOutlineCount++;
            return parent == null ? document.AddOutline(text) : parent.AddChild(text);
        }

        OfficeLimitExceededException OutlineLimitExceeded() =>
            new OfficeLimitExceededException(OfficeLimitOwners.Opml, nameof(options.MaxStructureNodes), options.MaxStructureNodes, message: $"The OPML reverse conversion exceeds MaxStructureNodes ({options.MaxStructureNodes}).");

        bool IsSupplementaryBlock(OfficeDocumentModelBlock block) =>
            !IsOrphanedProjectedBlock(block, structureNodesById, model.Format == OfficeDocumentFormat.Opml) &&
            !IsDerivedBlock(block, structureNodesById);

        void Add(OfficeDocumentModelNode node, OpmlOutline? parent) {
            if (!string.Equals(node.Kind, "outline", StringComparison.OrdinalIgnoreCase)) {
                diagnostics.Add(new OpmlDiagnostic("OPML104", OfficeDiagnosticSeverity.Warning,
                    $"Shared node kind '{node.Kind}' was normalized to an OPML outline.", node.Location.HeadingPath));
            }
            string outlineText = ResolveOutlineText(node);
            OpmlOutline outline = AddOutline(outlineText, parent);
            foreach (KeyValuePair<string, string> attribute in node.Attributes) {
                try { outline.SetAttribute(XName.Get(attribute.Key), attribute.Value); } catch (Exception exception) when (exception is ArgumentException || exception is System.Xml.XmlException) {
                    diagnostics.Add(new OpmlDiagnostic("OPML100", OfficeDiagnosticSeverity.Warning,
                        $"Attribute name '{attribute.Key}' could not be represented in OPML.", node.Location.HeadingPath));
                }
            }
            outline.Text = outlineText;
            foreach (OfficeDocumentModelNode child in node.Children) Add(child, outline);
        }

        string ResolveOutlineText(OfficeDocumentModelNode node) {
            if (!node.Attributes.TryGetValue("text", out string? attributeText) ||
                string.Equals(attributeText, node.Text, StringComparison.Ordinal)) return node.Text;
            OfficeDocumentModelBlock? projectedBlock = null;
            if (!string.IsNullOrEmpty(node.Id)) {
                textProjectionBlocks ??= FindTextProjectionBlocks();
                textProjectionBlocks.TryGetValue(node, out projectedBlock);
            }
            bool synchronizedPrimaryProjection = projectedBlock != null &&
                string.Equals(projectedBlock.Text, node.Text, StringComparison.Ordinal);
            bool sourceMatchesAttribute = HeadingPathIdentifiesOriginalText(node.Location.HeadingPath, attributeText);
            bool sourceMatchesPrimary = HeadingPathIdentifiesOriginalText(node.Location.HeadingPath, node.Text);
            bool primaryProjectionWasEdited = synchronizedPrimaryProjection && sourceMatchesAttribute && !sourceMatchesPrimary;
            bool attributeWins = synchronizedPrimaryProjection &&
                (sourceMatchesPrimary && !sourceMatchesAttribute ||
                 !sourceMatchesPrimary && !sourceMatchesAttribute && string.IsNullOrEmpty(node.Location.HeadingPath)) &&
                !string.Equals(projectedBlock!.Text, attributeText, StringComparison.Ordinal);
            diagnostics.Add(new OpmlDiagnostic("OPML110", OfficeDiagnosticSeverity.Warning,
                attributeWins
                    ? "The outline text attribute differed from synchronized Structure and Blocks projections; the attribute took precedence."
                    : primaryProjectionWasEdited
                        ? "The outline text attribute differed from synchronized edited Structure and Blocks projections; the primary text took precedence."
                        : "The outline text attribute and primary text contain conflicting values; the primary text took precedence.",
                node.Location.HeadingPath));
            return attributeWins ? attributeText : node.Text;
        }

        Dictionary<OfficeDocumentModelNode, OfficeDocumentModelBlock> FindTextProjectionBlocks() {
            // Retain only the first matching block for each structural text conflict.
            Dictionary<string, List<OfficeDocumentModelNode>> pending = structureNodes
                .Where(node => !string.IsNullOrEmpty(node.Id) &&
                    node.Attributes.TryGetValue("text", out string? attributeText) &&
                    !string.Equals(attributeText, node.Text, StringComparison.Ordinal))
                .GroupBy(node => node.Id, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.Ordinal);
            var matches = new Dictionary<OfficeDocumentModelNode, OfficeDocumentModelBlock>();
            int remainingBlockBudget = options.MaxStructureNodes - structureNodes.Count;
            foreach (OfficeDocumentModelBlock block in model.Blocks) {
                if (IsSupplementaryBlock(block)) {
                    if (remainingBlockBudget == 0) throw OutlineLimitExceeded();
                    remainingBlockBudget--;
                }
                if (string.IsNullOrEmpty(block.Id) || !pending.TryGetValue(block.Id, out List<OfficeDocumentModelNode>? nodes)) continue;
                for (int index = nodes.Count - 1; index >= 0; index--) {
                    OfficeDocumentModelNode node = nodes[index];
                    if (block.Level != node.Level || !string.Equals(block.Kind, node.Kind, StringComparison.OrdinalIgnoreCase)) continue;
                    matches[node] = block;
                    nodes.RemoveAt(index);
                }
                if (nodes.Count != 0) continue;
                pending.Remove(block.Id);
                if (pending.Count == 0) break;
            }
            return matches;
        }

        static bool HeadingPathIdentifiesOriginalText(string? headingPath, string text) {
            if (string.IsNullOrEmpty(headingPath)) return false;
            string projectedPath = OfficeDocumentHeadingPath.Append(null, text, " / ");
            return string.Equals(headingPath, projectedPath, StringComparison.Ordinal) ||
                headingPath!.EndsWith(" / " + projectedPath, StringComparison.Ordinal);
        }

        bool AddFlatLink(OfficeDocumentModelLink link) {
            string text = link.Text ?? link.Uri ?? link.DestinationName ?? link.Id;
            bool represented = false;
            if (!string.IsNullOrWhiteSpace(link.Uri)) {
                OpmlOutline outline = AddOutline(text);
                if (string.Equals(link.Kind, "subscription", StringComparison.OrdinalIgnoreCase)) {
                    outline.Type = "rss";
                    outline.XmlUrl = link.Uri;
                } else if (string.Equals(link.Kind, "html", StringComparison.OrdinalIgnoreCase)) {
                    outline.HtmlUrl = link.Uri;
                } else {
                    outline.Type = "link";
                    outline.Url = link.Uri;
                }
                represented = true;
            }
            bool hasUnsupportedTarget = !string.IsNullOrWhiteSpace(link.DestinationName) || link.DestinationPageNumber.HasValue ||
                !string.IsNullOrWhiteSpace(link.DestinationMode) || !string.IsNullOrWhiteSpace(link.NamedAction) ||
                !string.IsNullOrWhiteSpace(link.RemoteFile) || !string.IsNullOrWhiteSpace(link.RemoteDestinationName) ||
                link.RemoteDestinationPageNumber.HasValue || link.Region != null;
            if (!represented || hasUnsupportedTarget) {
                diagnostics.Add(new OpmlDiagnostic("OPML106", OfficeDiagnosticSeverity.Warning,
                    represented
                        ? $"Shared link '{link.Id}' was emitted, but one or more additional target or geometry fields could not be represented in OPML."
                        : $"Shared link '{link.Id}' had no OPML-representable URI.",
                    link.Location?.HeadingPath));
            }
            return represented;
        }

        foreach (OfficeDocumentModelTable table in model.Tables) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                $"Shared table '{table.Title ?? table.Kind ?? "unnamed"}' cannot be represented in OPML and was omitted.",
                table.Location?.HeadingPath));
        }
        foreach (OfficeDocumentModelAsset asset in model.Assets) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                $"Shared asset '{asset.Id}' cannot be represented in OPML and was omitted.",
                asset.Location?.HeadingPath));
        }
        foreach (OfficeDocumentModelPage page in model.Pages) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                $"Shared page '{page.Name ?? (page.Number.HasValue ? page.Number.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) : "unnamed")}' cannot be represented in OPML and was omitted.",
                page.Location?.HeadingPath));
        }
        foreach (OfficeDocumentModelFormField form in model.Forms) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                $"Shared form field '{form.Id}' cannot be represented in OPML and was omitted.",
                form.Location?.HeadingPath));
        }
        foreach (OfficeDocumentModelVisual visual in model.Visuals) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                $"Shared visual '{visual.SourceName ?? visual.Kind}' cannot be represented in OPML and was omitted.",
                visual.Location?.HeadingPath));
        }
        if (!string.IsNullOrEmpty(model.Markdown)) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                "Shared Markdown content cannot be represented in OPML and was omitted."));
        }
        if (!string.IsNullOrEmpty(model.Html)) {
            diagnostics.Add(new OpmlDiagnostic("OPML108", OfficeDiagnosticSeverity.Warning,
                "Shared HTML content cannot be represented in OPML and was omitted."));
        }

        if (model.Structure.Count > 0) {
            foreach (OfficeDocumentModelNode node in model.Structure) Add(node, null);
            foreach (OfficeDocumentModelBlock block in model.Blocks.Where(IsSupplementaryBlock)) {
                AddOutline(block.Text);
                diagnostics.Add(new OpmlDiagnostic("OPML107", OfficeDiagnosticSeverity.Warning,
                    $"Supplementary shared block '{block.Id}' was appended as a top-level outline because it was not represented by recursive Structure.",
                    block.Location?.HeadingPath));
            }
            foreach (OfficeDocumentModelLink link in model.Links.Where(link =>
                         !IsOrphanedProjectedLink(link, structureNodesById, model.Format == OfficeDocumentFormat.Opml) &&
                         !IsDerivedLink(link, structureNodesById, model.Format == OfficeDocumentFormat.Opml))) {
                if (AddFlatLink(link)) {
                    diagnostics.Add(new OpmlDiagnostic("OPML107", OfficeDiagnosticSeverity.Warning,
                        $"Supplementary shared link '{link.Id}' was appended as a top-level outline because it was not represented by recursive Structure.",
                        link.Location?.HeadingPath));
                }
            }
        } else {
            bool reportedFlatProjection = false;
            foreach (OfficeDocumentModelBlock block in model.Blocks) {
                if (IsOrphanedProjectedBlock(block, structureNodesById, model.Format == OfficeDocumentFormat.Opml)) continue;
                ReportFlatProjection();
                AddOutline(block.Text);
            }
            foreach (OfficeDocumentModelLink link in model.Links) {
                if (IsOrphanedProjectedLink(link, structureNodesById, model.Format == OfficeDocumentFormat.Opml)) continue;
                ReportFlatProjection();
                AddFlatLink(link);
            }

            void ReportFlatProjection() {
                if (reportedFlatProjection) return;
                diagnostics.Add(new OpmlDiagnostic("OPML101", OfficeDiagnosticSeverity.Warning,
                    "The shared model had no recursive Structure; flat Blocks and Links were emitted as top-level outlines."));
                reportedFlatProjection = true;
            }
        }
        foreach (OpmlDiagnostic diagnostic in document.Validate().Diagnostics.Where(candidate =>
                     candidate.Severity == OfficeDiagnosticSeverity.Error)) {
            diagnostics.Add(diagnostic);
        }
        return (document, new OpmlConversionReport(diagnostics.ToArray()));

        static bool IsDerivedBlock(OfficeDocumentModelBlock block, ILookup<string, OfficeDocumentModelNode> nodesById) {
            if (string.IsNullOrEmpty(block.Id) || block.Marker != null || block.Region != null ||
                !string.Equals(block.Kind, "outline", StringComparison.OrdinalIgnoreCase)) return false;
            return nodesById[block.Id].Any(node => {
                if (!string.Equals(node.Kind, "outline", StringComparison.OrdinalIgnoreCase) || node.Level != block.Level) return false;
                if (string.Equals(node.Text, block.Text, StringComparison.Ordinal)) return true;
                bool recursiveTextWasEdited = !HeadingPathIdentifiesOriginalText(node.Location?.HeadingPath, node.Text);
                bool flatTextIsOriginal = HeadingPathIdentifiesOriginalText(block.Location?.HeadingPath, block.Text);
                return recursiveTextWasEdited && flatTextIsOriginal &&
                    string.Equals(node.Location?.HeadingPath, block.Location?.HeadingPath, StringComparison.Ordinal);
            });
        }

        static bool IsOrphanedProjectedBlock(
            OfficeDocumentModelBlock block,
            ILookup<string, OfficeDocumentModelNode> nodesById,
            bool isOpmlProjection) =>
            isOpmlProjection && block.Marker == null && block.Region == null &&
            string.Equals(block.Kind, "outline", StringComparison.OrdinalIgnoreCase) &&
            TryGetProjectedOutlineId(block.Id, "outline-", out string nodeId, out int index) &&
            block.Location?.BlockIndex == index &&
            !nodesById[nodeId].Any();

        static bool IsOrphanedProjectedLink(
            OfficeDocumentModelLink link,
            ILookup<string, OfficeDocumentModelNode> nodesById,
            bool isOpmlProjection) {
            const string prefix = "opml-link-";
            if (!isOpmlProjection || string.IsNullOrEmpty(link.Id) ||
                !link.Id.StartsWith(prefix, StringComparison.Ordinal)) return false;
            int kindSeparator = link.Id.LastIndexOf('-');
            if (kindSeparator <= prefix.Length) return false;
            string kind = link.Id.Substring(kindSeparator + 1);
            if (!(string.Equals(kind, "url", StringComparison.Ordinal) ||
                  string.Equals(kind, "subscription", StringComparison.Ordinal) ||
                  string.Equals(kind, "html", StringComparison.Ordinal)) ||
                !string.Equals(kind, link.Kind, StringComparison.OrdinalIgnoreCase) ||
                link.Location?.BlockAnchor == null ||
                !link.Location.BlockAnchor.StartsWith("opml-link-projection-sha256:", StringComparison.Ordinal)) return false;
            return TryGetProjectedOutlineId(
                link.Id.Substring(0, kindSeparator), prefix, out string nodeId, out int index) &&
                link.Location?.BlockIndex == index && !nodesById[nodeId].Any();
        }

        static bool TryGetProjectedOutlineId(string? projectionId, string prefix, out string nodeId, out int index) {
            nodeId = string.Empty;
            index = -1;
            if (string.IsNullOrEmpty(projectionId) || !projectionId!.StartsWith(prefix, StringComparison.Ordinal)) return false;
            string suffix = projectionId.Substring(prefix.Length);
            if (!int.TryParse(suffix, System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out index) || index < 0) return false;
            nodeId = "outline-" + suffix;
            return true;
        }

        static bool IsDerivedLink(
            OfficeDocumentModelLink link,
            ILookup<string, OfficeDocumentModelNode> nodesById,
            bool isOpmlProjection) {
            const string prefix = "opml-link-";
            if (string.IsNullOrEmpty(link.Id) || !link.Id.StartsWith(prefix, StringComparison.Ordinal) || string.IsNullOrEmpty(link.Uri) ||
                link.Region != null ||
                !string.IsNullOrWhiteSpace(link.DestinationName) || link.DestinationPageNumber.HasValue ||
                !string.IsNullOrWhiteSpace(link.DestinationMode) || !string.IsNullOrWhiteSpace(link.NamedAction) ||
                !string.IsNullOrWhiteSpace(link.RemoteFile) || !string.IsNullOrWhiteSpace(link.RemoteDestinationName) ||
                link.RemoteDestinationPageNumber.HasValue) return false;
            int kindSeparator = link.Id.LastIndexOf('-');
            if (kindSeparator <= prefix.Length) return false;
            string nodeId = "outline-" + link.Id.Substring(prefix.Length, kindSeparator - prefix.Length);
            string kind = link.Id.Substring(kindSeparator + 1);
            string? attributeName = string.Equals(kind, "url", StringComparison.Ordinal) ? "url"
                : string.Equals(kind, "subscription", StringComparison.Ordinal) ? "xmlUrl"
                : string.Equals(kind, "html", StringComparison.Ordinal) ? "htmlUrl" : null;
            if (attributeName == null || !string.Equals(kind, link.Kind, StringComparison.OrdinalIgnoreCase)) return false;
            bool unchangedProjectedLink = isOpmlProjection && string.Equals(
                link.Location?.BlockAnchor,
                BuildProjectedLinkBaseline(link.Kind, link.Text, link.Uri),
                StringComparison.Ordinal);
            return nodesById[nodeId].Any(node => {
                bool exactProjection =
                    (link.Text == null || string.Equals(node.Text, link.Text, StringComparison.Ordinal)) &&
                    node.Attributes.TryGetValue(attributeName, out string? value) &&
                    string.Equals(value, link.Uri, StringComparison.Ordinal);
                return exactProjection || unchangedProjectedLink;
            });
        }
    }

    private static string BuildProjectedLinkBaseline(string? kind, string? text, string? uri) {
        string payload = (kind ?? string.Empty) + "\0" + (text ?? string.Empty) + "\0" + (uri ?? string.Empty);
        using SHA256 hash = SHA256.Create();
        return "opml-link-projection-sha256:" + Convert.ToBase64String(hash.ComputeHash(Encoding.UTF8.GetBytes(payload)));
    }

    private IReadOnlyList<OfficeDocumentModelMetadataEntry> BuildMetadata(
        OpmlDiagnosticCollector diagnostics,
        CancellationToken cancellationToken) {
        var values = new List<OfficeDocumentModelMetadataEntry> {
            new OfficeDocumentModelMetadataEntry {
                Id = "opml-version", Category = "opml", Name = "version", Value = DeclaredVersion, ValueType = "string"
            }
        };
        int index = 0;
        foreach (XElement element in HeadElement.Elements()) {
            cancellationToken.ThrowIfCancellationRequested();
            if (element.HasElements) {
                diagnostics.Add(new OpmlDiagnostic("OPML201", OfficeDiagnosticSeverity.Warning,
                    $"Head extension element '{element.Name}' contains nested XML that is not represented by shared metadata.", "/opml/head"));
            }
            var attributes = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (XAttribute attribute in element.Attributes()) {
                cancellationToken.ThrowIfCancellationRequested();
                attributes.Add(attribute.Name.ToString(), attribute.Value);
            }
            values.Add(new OfficeDocumentModelMetadataEntry {
                Id = "opml-head-" + index++,
                Category = "opml.head",
                Name = element.Name.ToString(),
                Value = OpmlHead.GetStandardElementOrder(element.Name) >= 0 ? OpmlHead.ReadScalarText(element) : element.Value,
                ValueType = "string",
                Attributes = attributes
            });
        }
        if (AnyWithCancellation(Root.Attributes(), attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "version")) {
            diagnostics.Add(new OpmlDiagnostic("OPML202", OfficeDiagnosticSeverity.Warning,
                "OPML root extension attributes remain native but are not represented by the shared document model.", "/opml"));
        }
        if (AnyWithCancellation(HeadElement.Attributes(), attribute => !attribute.IsNamespaceDeclaration)) {
            diagnostics.Add(new OpmlDiagnostic("OPML208", OfficeDiagnosticSeverity.Warning,
                "OPML head extension attributes remain native but are not represented by shared metadata.", "/opml/head"));
        }
        if (AnyWithCancellation(BodyElement.Attributes(), attribute => !attribute.IsNamespaceDeclaration)) {
            diagnostics.Add(new OpmlDiagnostic("OPML209", OfficeDiagnosticSeverity.Warning,
                "OPML body extension attributes remain native but are not represented by the shared outline model.", "/opml/body"));
        }
        if (AnyWithCancellation(BodyElement.Elements(), element => element.Name != "outline")) {
            diagnostics.Add(new OpmlDiagnostic("OPML203", OfficeDiagnosticSeverity.Warning,
                "OPML body extension elements remain native but are not represented by the shared outline model.", "/opml/body"));
        }
        if (AnyWithCancellation(Root.Elements(), element => element.Name != "head" && element.Name != "body")) {
            diagnostics.Add(new OpmlDiagnostic("OPML205", OfficeDiagnosticSeverity.Warning,
                "OPML root extension elements remain native but are not represented by the shared document model.", "/opml"));
        }
        bool hasUnrepresentedText = HasSignificantText(Root.Nodes().OfType<XText>()) ||
            HasSignificantText(HeadElement.Nodes().OfType<XText>()) ||
            HasSignificantText(BodyElement.Nodes().OfType<XText>()) || HasSignificantOutlineText();
        if (hasUnrepresentedText) {
            diagnostics.Add(new OpmlDiagnostic("OPML206", OfficeDiagnosticSeverity.Warning,
                "Significant element text remains native but is not represented by the shared outline model."));
        }
        if (HasOutlineExtensionElements()) {
            diagnostics.Add(new OpmlDiagnostic("OPML207", OfficeDiagnosticSeverity.Warning,
                "Outline extension elements remain native but are not represented by the shared outline model.", "/opml/body"));
        }
        if (HasUnrepresentedMarkup()) {
            diagnostics.Add(new OpmlDiagnostic("OPML204", OfficeDiagnosticSeverity.Warning,
                "Comments and processing instructions remain native but are not represented by the shared document model."));
        }
        return values;

        bool HasSignificantText(IEnumerable<XText> nodes) {
            foreach (XText text in nodes) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!string.IsNullOrWhiteSpace(text.Value)) return true;
            }
            return false;
        }

        bool HasSignificantOutlineText() {
            foreach (XElement outline in BodyElement.Descendants("outline")) {
                cancellationToken.ThrowIfCancellationRequested();
                if (HasSignificantText(outline.Nodes().OfType<XText>())) return true;
            }
            return false;
        }

        bool HasOutlineExtensionElements() {
            foreach (XElement outline in BodyElement.Descendants("outline")) {
                cancellationToken.ThrowIfCancellationRequested();
                if (AnyWithCancellation(outline.Elements(), element => element.Name != "outline")) return true;
            }
            return false;
        }

        bool AnyWithCancellation<T>(IEnumerable<T> items, Func<T, bool> predicate) {
            foreach (T item in items) {
                cancellationToken.ThrowIfCancellationRequested();
                if (predicate(item)) return true;
            }
            return false;
        }

        bool HasUnrepresentedMarkup() {
            foreach (XNode node in _xml.DescendantNodes()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (node is XComment || node is XProcessingInstruction) return true;
            }
            return false;
        }
    }
}
