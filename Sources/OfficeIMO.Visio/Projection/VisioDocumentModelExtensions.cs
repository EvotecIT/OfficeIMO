using OfficeIMO;
using OfficeIMO.Drawing;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Visio;

/// <summary>Projects Visio documents into the dependency-free OfficeIMO document model.</summary>
public static class VisioDocumentModelExtensions {
    /// <summary>Projects an already loaded Visio document into the neutral document model.</summary>
    public static OfficeDocumentModel ToOfficeDocumentModel(
        this VisioDocument document,
        string? sourceName = null,
        VisioDocumentProjectionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        if (sourceName != null && string.IsNullOrWhiteSpace(sourceName)) {
            throw new ArgumentException("Source name cannot be empty.", nameof(sourceName));
        }

        VisioDocumentProjectionOptions operation = (options ?? new VisioDocumentProjectionOptions()).Snapshot();
        cancellationToken.ThrowIfCancellationRequested();

        string logicalSourceName = sourceName ?? document.FilePath ?? "document.vsdx";
        var source = new OfficeDocumentModelSource {
            Path = logicalSourceName,
            SourceId = BuildSourceId(logicalSourceName),
            Title = document.Properties.Title,
            Author = document.Properties.Author
        };
        VisioInspectionSnapshot snapshot = document.Inspect(operation.MaxTableRows);
        OfficeDocumentModelBlock[] blocks = BuildBlocks(snapshot, logicalSourceName).ToArray();
        OfficeDocumentModelTable[] tables = BuildTables(snapshot, logicalSourceName, operation.MaxTableRows).ToArray();
        VisioPage[] orderedPages = GetSnapshotOrderedPages(document, snapshot).ToArray();
        OfficeDocumentModelLink[] links = BuildLinks(orderedPages, logicalSourceName).ToArray();
        var diagnostics = new List<OfficeDocumentModelDiagnostic>();
        OfficeDocumentModelAsset[] assets = BuildAssets(orderedPages, logicalSourceName, operation, diagnostics, cancellationToken).ToArray();
        OfficeDocumentModelVisual[] visuals = BuildVisuals(snapshot, logicalSourceName).ToArray();
        OfficeDocumentModelPage[] pages = BuildPages(snapshot, logicalSourceName, blocks, tables, links, assets).ToArray();

        return new OfficeDocumentModel {
            Format = OfficeDocumentFormat.Visio,
            Source = source,
            CapabilitiesUsed = BuildCapabilities(operation),
            Markdown = pages.Length == 0
                ? null
                : string.Join(Environment.NewLine + Environment.NewLine, pages.Select(static page => page.Markdown)),
            Metadata = BuildMetadata(snapshot, tables, links, assets, visuals),
            Pages = pages,
            Blocks = blocks,
            Tables = tables,
            Assets = assets,
            Links = links,
            Forms = Array.Empty<OfficeDocumentModelFormField>(),
            Visuals = visuals,
            Diagnostics = diagnostics.ToArray()
        };
    }

    private static IReadOnlyList<string> BuildCapabilities(VisioDocumentProjectionOptions options) {
        var capabilities = new List<string> {
            "officeimo.visio.document-model",
            "officeimo.visio.inspection-snapshot",
            "officeimo.visio.topology-visual"
        };
        if (options.IncludeSvgPreviewAssets) capabilities.Add("officeimo.visio.svg-preview");
        if (options.IncludePngPreviewAssets) capabilities.Add("officeimo.visio.png-preview");
        return capabilities;
    }

    private static IEnumerable<OfficeDocumentModelBlock> BuildBlocks(
        VisioInspectionSnapshot snapshot,
        string sourceName) {
        for (int pageIndex = 0; pageIndex < snapshot.Pages.Count; pageIndex++) {
            VisioInspectionPageSnapshot page = snapshot.Pages[pageIndex];
            foreach (VisioInspectionShapeSnapshot shape in page.Shapes) {
                yield return new OfficeDocumentModelBlock {
                    Id = "visio-page-" + (pageIndex + 1).ToString("D4", CultureInfo.InvariantCulture) + "-shape-" + shape.Id,
                    Kind = ResolveShapeKind(shape),
                    Text = BuildShapeText(shape),
                    Location = BuildLocation(sourceName, pageIndex, "shape", "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-shape-" + shape.Id),
                    Region = new OfficeDocumentModelRegion {
                        X = InchesToPoints(shape.PinXInches - (shape.WidthInches / 2D)),
                        Y = InchesToPoints(shape.PinYInches - (shape.HeightInches / 2D)),
                        Width = InchesToPoints(shape.WidthInches),
                        Height = InchesToPoints(shape.HeightInches)
                    }
                };
            }

            foreach (VisioInspectionConnectorSnapshot connector in page.Connectors) {
                yield return new OfficeDocumentModelBlock {
                    Id = "visio-page-" + (pageIndex + 1).ToString("D4", CultureInfo.InvariantCulture) + "-connector-" + connector.Id,
                    Kind = "connector",
                    Text = BuildConnectorText(connector),
                    Location = BuildLocation(sourceName, pageIndex, "connector", "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-connector-" + connector.Id)
                };
            }
        }
    }

    private static IEnumerable<OfficeDocumentModelTable> BuildTables(
        VisioInspectionSnapshot snapshot,
        string sourceName,
        int maxTableRows) {
        for (int pageIndex = 0; pageIndex < snapshot.Pages.Count; pageIndex++) {
            VisioInspectionPageSnapshot page = snapshot.Pages[pageIndex];
            var rows = new List<IReadOnlyList<string>>();
            foreach (VisioInspectionShapeSnapshot shape in page.Shapes) {
                AddShapeDataRows(rows, maxTableRows,
                    "shape", shape.Id, shape.Text, shape.ShapeData);
            }
            foreach (VisioInspectionConnectorSnapshot connector in page.Connectors) {
                AddShapeDataRows(rows, maxTableRows,
                    "connector", connector.Id, connector.Label, connector.ShapeData);
            }
            if (page.TotalShapeDataRows == 0) continue;

            yield return new OfficeDocumentModelTable {
                Title = page.Name + " Shape Data",
                Kind = "visio-shape-data",
                Location = BuildLocation(sourceName, pageIndex, "shape-data", "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-shape-data"),
                Columns = new[] { "OwnerType", "OwnerId", "OwnerText", "Name", "Label", "Value", "Type", "Prompt" },
                Rows = rows,
                TotalRowCount = page.TotalShapeDataRows,
                Truncated = page.TotalShapeDataRows > rows.Count
            };
        }
    }

    private static IEnumerable<OfficeDocumentModelPage> BuildPages(
        VisioInspectionSnapshot snapshot,
        string sourceName,
        IReadOnlyList<OfficeDocumentModelBlock> blocks,
        IReadOnlyList<OfficeDocumentModelTable> tables,
        IReadOnlyList<OfficeDocumentModelLink> links,
        IReadOnlyList<OfficeDocumentModelAsset> assets) {
        for (int pageIndex = 0; pageIndex < snapshot.Pages.Count; pageIndex++) {
            VisioInspectionPageSnapshot page = snapshot.Pages[pageIndex];
            int pageNumber = pageIndex + 1;
            yield return new OfficeDocumentModelPage {
                Number = pageNumber,
                Name = page.Name,
                Text = BuildPageText(page),
                Markdown = BuildPageMarkdown(snapshot, page),
                Width = InchesToPoints(page.WidthInches),
                Height = InchesToPoints(page.HeightInches),
                Location = BuildLocation(sourceName, pageIndex, "page", "page-" + pageNumber.ToString(CultureInfo.InvariantCulture)),
                Blocks = blocks.Where(block => block.Location.PageNumber == pageNumber).ToArray(),
                Tables = tables.Where(table => table.Location?.PageNumber == pageNumber).ToArray(),
                Assets = assets.Where(asset => asset.Location.PageNumber == pageNumber).ToArray(),
                Links = links.Where(link => link.Location.PageNumber == pageNumber).ToArray(),
                Forms = Array.Empty<OfficeDocumentModelFormField>()
            };
        }
    }

    private static IEnumerable<VisioPage> GetSnapshotOrderedPages(
        VisioDocument document,
        VisioInspectionSnapshot snapshot) {
        foreach (VisioInspectionPageSnapshot snapshotPage in snapshot.Pages) {
            VisioPage? page = document.Pages.FirstOrDefault(candidate => candidate.Id == snapshotPage.Id);
            if (page != null) yield return page;
        }
    }

    private static IEnumerable<OfficeDocumentModelLink> BuildLinks(
        IReadOnlyList<VisioPage> pages,
        string sourceName) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            VisioPage page = pages[pageIndex];
            foreach (VisioShape shape in page.AllShapes()) {
                for (int linkIndex = 0; linkIndex < shape.Hyperlinks.Count; linkIndex++) {
                    VisioHyperlink link = shape.Hyperlinks[linkIndex];
                    yield return BuildLink(
                        "visio-page-" + (pageIndex + 1).ToString("D4", CultureInfo.InvariantCulture) + "-shape-" + shape.Id + "-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                        link,
                        sourceName,
                        pageIndex,
                        "shape",
                        shape.Id,
                        new OfficeDocumentModelRegion {
                            X = InchesToPoints(shape.PinXInches - (shape.WidthInches / 2D)),
                            Y = InchesToPoints(shape.PinYInches - (shape.HeightInches / 2D)),
                            Width = InchesToPoints(shape.WidthInches),
                            Height = InchesToPoints(shape.HeightInches)
                        });
                }
            }
            foreach (VisioConnector connector in page.Connectors) {
                for (int linkIndex = 0; linkIndex < connector.Hyperlinks.Count; linkIndex++) {
                    yield return BuildLink(
                        "visio-page-" + (pageIndex + 1).ToString("D4", CultureInfo.InvariantCulture) + "-connector-" + connector.Id + "-link-" + linkIndex.ToString("D4", CultureInfo.InvariantCulture),
                        connector.Hyperlinks[linkIndex],
                        sourceName,
                        pageIndex,
                        "connector",
                        connector.Id,
                        null);
                }
            }
        }
    }

    private static OfficeDocumentModelLink BuildLink(
        string id,
        VisioHyperlink link,
        string sourceName,
        int pageIndex,
        string ownerKind,
        string ownerId,
        OfficeDocumentModelRegion? region) => new OfficeDocumentModelLink {
            Id = id,
            Kind = string.IsNullOrWhiteSpace(link.Address) ? "internal" : "uri",
            Uri = link.Address,
            DestinationName = link.SubAddress,
            Text = link.Description,
            Location = BuildLocation(sourceName, pageIndex, ownerKind + "-hyperlink", "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-" + ownerKind + "-" + ownerId + "-link"),
            Region = region
        };

    private static IEnumerable<OfficeDocumentModelAsset> BuildAssets(
        IReadOnlyList<VisioPage> pages,
        string sourceName,
        VisioDocumentProjectionOptions options,
        ICollection<OfficeDocumentModelDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (options.IncludeSvgPreviewAssets) {
                OfficeImageExportResult result = RenderPreview(pages[pageIndex], options, OfficeImageExportFormat.Svg, cancellationToken);
                AddPreviewDiagnostics(result, sourceName, pageIndex, "preview-svg", diagnostics);
                yield return BuildPreviewAsset(sourceName, pageIndex, "preview-svg", "image/svg+xml", ".svg", result.Bytes);
            }
            if (options.IncludePngPreviewAssets) {
                OfficeImageExportResult result = RenderPreview(pages[pageIndex], options, OfficeImageExportFormat.Png, cancellationToken);
                AddPreviewDiagnostics(result, sourceName, pageIndex, "preview-png", diagnostics);
                yield return BuildPreviewAsset(
                    sourceName,
                    pageIndex,
                    "preview-png",
                    "image/png",
                    ".png",
                    result.Bytes);
            }
        }
    }

    private static OfficeImageExportResult RenderPreview(VisioPage page, VisioDocumentProjectionOptions options,
        OfficeImageExportFormat format, CancellationToken cancellationToken) {
        VisioImageExportOptions preview = options.PreviewImageOptions.Clone();
        preview.Format = format;
        return page.ToImage(preview, cancellationToken);
    }

    private static void AddPreviewDiagnostics(
        OfficeImageExportResult result,
        string sourceName,
        int pageIndex,
        string kind,
        ICollection<OfficeDocumentModelDiagnostic> diagnostics) {
        foreach (OfficeDiagnostic diagnostic in result.Diagnostics) {
            diagnostics.Add(new OfficeDocumentModelDiagnostic {
                Severity = diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                Category = OfficeDocumentModelDiagnosticCategory.Content,
                Code = diagnostic.Code,
                Message = diagnostic.Message,
                Source = "OfficeIMO.Visio",
                IsRecoverable = diagnostic.Severity != OfficeDiagnosticSeverity.Error,
                Location = BuildLocation(sourceName, pageIndex, kind, "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-" + kind),
                Attributes = new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["lossKind"] = diagnostic.LossKind.ToString(),
                    ["imageSource"] = diagnostic.Location ?? result.Source ?? string.Empty,
                    ["sourcePath"] = sourceName,
                    ["sourcePage"] = (pageIndex + 1).ToString(CultureInfo.InvariantCulture),
                    ["previewKind"] = kind
                }
            });
        }
    }

    private static OfficeDocumentModelAsset BuildPreviewAsset(
        string sourceName,
        int pageIndex,
        string kind,
        string mediaType,
        string extension,
        byte[] payload) {
        string id = "visio-page-" + (pageIndex + 1).ToString("D4", CultureInfo.InvariantCulture) + "-" + kind;
        return new OfficeDocumentModelAsset {
            Id = id,
            Kind = kind,
            MediaType = mediaType,
            Extension = extension,
            FileName = id + extension,
            LengthBytes = payload.LongLength,
            PayloadHash = ComputeSha256Hex(payload),
            PayloadBytes = payload,
            Location = BuildLocation(sourceName, pageIndex, kind, "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-" + kind)
        };
    }

    private static IEnumerable<OfficeDocumentModelVisual> BuildVisuals(
        VisioInspectionSnapshot snapshot,
        string sourceName) {
        for (int pageIndex = 0; pageIndex < snapshot.Pages.Count; pageIndex++) {
            VisioInspectionPageSnapshot page = snapshot.Pages[pageIndex];
            string content = BuildTopologyPayload(page);
            yield return new OfficeDocumentModelVisual {
                Kind = "network",
                Language = "officeimo-visio-topology-v1",
                Content = content,
                PayloadHash = ComputeSha256Hex(Encoding.UTF8.GetBytes(content)),
                SourceName = page.Name,
                Width = InchesToPoints(page.WidthInches),
                Height = InchesToPoints(page.HeightInches),
                PlacedWidth = InchesToPoints(page.WidthInches),
                PlacedHeight = InchesToPoints(page.HeightInches),
                PlacementCount = 1,
                HasGeometry = true,
                IsAxisAligned = true,
                Location = BuildLocation(sourceName, pageIndex, "diagram", "page-" + (pageIndex + 1).ToString(CultureInfo.InvariantCulture) + "-topology")
            };
        }
    }

    private static string BuildTopologyPayload(VisioInspectionPageSnapshot page) {
        var builder = new StringBuilder();
        builder.Append("page\t").Append(EscapeTopologyValue(page.Id.ToString(CultureInfo.InvariantCulture))).Append('\t')
            .Append(EscapeTopologyValue(page.Name)).Append('\t')
            .Append(page.WidthInches.ToString(CultureInfo.InvariantCulture)).Append('\t')
            .Append(page.HeightInches.ToString(CultureInfo.InvariantCulture)).AppendLine();
        foreach (VisioInspectionShapeSnapshot shape in page.Shapes) {
            builder.Append("node\t").Append(EscapeTopologyValue(shape.Id)).Append('\t')
                .Append(EscapeTopologyValue(shape.Text)).Append('\t')
                .Append(EscapeTopologyValue(shape.MasterNameU)).Append('\t')
                .Append(shape.PinXInches.ToString(CultureInfo.InvariantCulture)).Append('\t')
                .Append(shape.PinYInches.ToString(CultureInfo.InvariantCulture)).AppendLine();
        }
        foreach (VisioInspectionConnectorSnapshot connector in page.Connectors) {
            builder.Append("edge\t").Append(EscapeTopologyValue(connector.Id)).Append('\t')
                .Append(EscapeTopologyValue(connector.FromId)).Append('\t')
                .Append(EscapeTopologyValue(connector.ToId)).Append('\t')
                .Append(EscapeTopologyValue(connector.Label)).Append('\t')
                .Append(connector.StartPoint.X.ToString(CultureInfo.InvariantCulture)).Append('\t')
                .Append(connector.StartPoint.Y.ToString(CultureInfo.InvariantCulture)).Append('\t')
                .Append(connector.EndPoint.X.ToString(CultureInfo.InvariantCulture)).Append('\t')
                .Append(connector.EndPoint.Y.ToString(CultureInfo.InvariantCulture)).AppendLine();
        }
        return builder.ToString().TrimEnd();
    }

    private static string EscapeTopologyValue(string? value) =>
        (value ?? string.Empty).Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");

    private static IReadOnlyList<OfficeDocumentModelMetadataEntry> BuildMetadata(
        VisioInspectionSnapshot snapshot,
        IReadOnlyList<OfficeDocumentModelTable> tables,
        IReadOnlyList<OfficeDocumentModelLink> links,
        IReadOnlyList<OfficeDocumentModelAsset> assets,
        IReadOnlyList<OfficeDocumentModelVisual> visuals) {
        var metadata = new List<OfficeDocumentModelMetadataEntry> {
            BuildCountMetadata("visio-page-count", "PageCount", snapshot.Pages.Count),
            BuildCountMetadata("visio-shape-count", "ShapeCount", snapshot.ShapeCount),
            BuildCountMetadata("visio-connector-count", "ConnectorCount", snapshot.ConnectorCount),
            BuildCountMetadata("visio-table-count", "TableCount", tables.Count),
            BuildCountMetadata("visio-link-count", "LinkCount", links.Count),
            BuildCountMetadata("visio-asset-count", "AssetCount", assets.Count),
            BuildCountMetadata("visio-visual-count", "VisualCount", visuals.Count)
        };
        if (!string.IsNullOrWhiteSpace(snapshot.ThemeType)) {
            metadata.Add(new OfficeDocumentModelMetadataEntry {
                Id = "visio-theme",
                Category = "visio.document",
                Name = "Theme",
                Value = snapshot.ThemeType,
                ValueType = "string"
            });
        }
        return metadata;
    }

    private static OfficeDocumentModelMetadataEntry BuildCountMetadata(string id, string name, int count) =>
        new OfficeDocumentModelMetadataEntry {
            Id = id,
            Category = "visio.summary",
            Name = name,
            Value = count.ToString(CultureInfo.InvariantCulture),
            ValueType = "count"
        };

    private static string BuildPageMarkdown(
        VisioInspectionSnapshot snapshot,
        VisioInspectionPageSnapshot page) {
        var builder = new StringBuilder();
        builder.Append("# ").AppendLine(string.IsNullOrWhiteSpace(page.Name) ? "Page " + page.Id.ToString(CultureInfo.InvariantCulture) : page.Name)
            .AppendLine()
            .Append("Document: ").AppendLine(string.IsNullOrWhiteSpace(snapshot.Title) ? "Untitled Visio document" : snapshot.Title)
            .Append("- Shapes: ").AppendLine(page.Shapes.Count.ToString(CultureInfo.InvariantCulture))
            .Append("- Connectors: ").AppendLine(page.Connectors.Count.ToString(CultureInfo.InvariantCulture));
        if (page.Layers.Count > 0) builder.Append("- Layers: ").AppendLine(string.Join(", ", page.Layers));
        if (page.Shapes.Count > 0) {
            builder.AppendLine().AppendLine("## Shapes");
            foreach (VisioInspectionShapeSnapshot shape in page.Shapes) {
                builder.Append("- ").Append(string.IsNullOrWhiteSpace(shape.Text) ? shape.Id : shape.Text)
                    .Append(" (`").Append(shape.Id).Append('`');
                if (!string.IsNullOrWhiteSpace(shape.MasterNameU)) builder.Append(", master `").Append(shape.MasterNameU).Append('`');
                builder.Append(')');
                if (shape.ShapeData.Count > 0) builder.Append(": ").Append(string.Join("; ", shape.ShapeData.Select(FormatShapeData)));
                builder.AppendLine();
            }
        }
        if (page.Connectors.Count > 0) {
            builder.AppendLine().AppendLine("## Connectors");
            foreach (VisioInspectionConnectorSnapshot connector in page.Connectors) {
                builder.Append("- ").Append(EndpointText(connector.FromId, connector.StartPoint)).Append(" -> ").Append(EndpointText(connector.ToId, connector.EndPoint));
                if (!string.IsNullOrWhiteSpace(connector.Label)) builder.Append(": ").Append(connector.Label);
                if (connector.ShapeData.Count > 0) builder.Append(" (").Append(string.Join("; ", connector.ShapeData.Select(FormatShapeData))).Append(')');
                builder.AppendLine();
            }
        }
        return builder.ToString().TrimEnd();
    }

    private static string EndpointText(string? id, OfficeIMO.Drawing.OfficePoint point) => id ??
        "(" + point.X.ToString("0.####", CultureInfo.InvariantCulture) + ", " + point.Y.ToString("0.####", CultureInfo.InvariantCulture) + ") in";

    private static string BuildPageText(VisioInspectionPageSnapshot page) {
        var parts = new List<string> {
            "Visio page " + page.Name + ": " + page.Shapes.Count.ToString(CultureInfo.InvariantCulture) + " shape(s), " + page.Connectors.Count.ToString(CultureInfo.InvariantCulture) + " connector(s)."
        };
        parts.AddRange(page.Shapes.Select(shape => string.IsNullOrWhiteSpace(shape.Text) ? shape.Id : shape.Text!));
        parts.AddRange(page.Connectors.Select(connector => string.IsNullOrWhiteSpace(connector.Label) ? EndpointText(connector.FromId, connector.StartPoint) + " -> " + EndpointText(connector.ToId, connector.EndPoint) : connector.Label!));
        return string.Join(Environment.NewLine, parts);
    }

    private static void AddShapeDataRows(
        List<IReadOnlyList<string>> rows,
        int maxTableRows,
        string ownerType,
        string ownerId,
        string? ownerText,
        IReadOnlyList<VisioInspectionShapeDataSnapshot> shapeDataRows) {
        foreach (VisioInspectionShapeDataSnapshot row in shapeDataRows) {
            if (rows.Count >= maxTableRows) continue;
            rows.Add(new[] {
                ownerType,
                ownerId,
                ownerText ?? string.Empty,
                row.Name,
                row.Label ?? string.Empty,
                row.Value ?? string.Empty,
                row.Type ?? string.Empty,
                row.Prompt ?? string.Empty
            });
        }
    }

    private static OfficeDocumentModelLocation BuildLocation(
        string sourceName,
        int pageIndex,
        string sourceBlockKind,
        string blockAnchor) => new OfficeDocumentModelLocation {
            Path = sourceName,
            PageNumber = pageIndex + 1,
            SourceBlockIndex = pageIndex,
            SourceBlockKind = sourceBlockKind,
            BlockAnchor = blockAnchor
        };

    private static string ResolveShapeKind(VisioInspectionShapeSnapshot shape) {
        if (shape.IsContainer) return "container";
        if (shape.IsCallout) return "callout";
        if (shape.IsBackgroundSurface) return "background";
        if (shape.IsDiagramAdornment) return "adornment";
        if (string.Equals(shape.Type, "Group", StringComparison.OrdinalIgnoreCase)) return "group";
        return "shape";
    }

    private static string BuildShapeText(VisioInspectionShapeSnapshot shape) {
        var builder = new StringBuilder(string.IsNullOrWhiteSpace(shape.Text) ? shape.Id : shape.Text);
        if (!string.IsNullOrWhiteSpace(shape.MasterNameU)) builder.Append(" [").Append(shape.MasterNameU).Append(']');
        if (shape.ShapeData.Count > 0) builder.Append(' ').Append(string.Join("; ", shape.ShapeData.Select(FormatShapeData)));
        return builder.ToString();
    }

    private static string BuildConnectorText(VisioInspectionConnectorSnapshot connector) {
        var builder = new StringBuilder().Append(EndpointText(connector.FromId, connector.StartPoint)).Append(" -> ").Append(EndpointText(connector.ToId, connector.EndPoint));
        if (!string.IsNullOrWhiteSpace(connector.Label)) builder.Append(": ").Append(connector.Label);
        if (connector.ShapeData.Count > 0) builder.Append(' ').Append(string.Join("; ", connector.ShapeData.Select(FormatShapeData)));
        return builder.ToString();
    }

    private static string FormatShapeData(VisioInspectionShapeDataSnapshot row) =>
        (string.IsNullOrWhiteSpace(row.Label) ? row.Name : row.Label!) + "=" + (row.Value ?? string.Empty);

    private static string BuildSourceId(string sourceName) =>
        "visio:" + ComputeSha256Hex(Encoding.UTF8.GetBytes(sourceName.Replace('\\', '/').ToUpperInvariant()));

    private static string ComputeSha256Hex(byte[] value) {
        using SHA256 algorithm = SHA256.Create();
        byte[] hash = algorithm.ComputeHash(value);
        var builder = new StringBuilder(hash.Length * 2);
        foreach (byte item in hash) builder.Append(item.ToString("x2", CultureInfo.InvariantCulture));
        return builder.ToString();
    }

    private static double InchesToPoints(double value) => value * 72D;
}
