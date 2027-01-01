using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        private static void ReportNonReconstructedLinks(PdfCore.PdfDocumentReadResult source, PdfWordExportOptions options, ImportNavigationMap navigation) {
            int linkCount = source.Links.Count(link => !TryResolveWordLinkTarget(link, options, navigation, out _));
            if (linkCount > 0) {
                AddWarning(
                    options,
                    "pdf-link-annotation-not-reconstructed",
                    "LinkAnnotation",
                    "PDF link annotations that are remote, named viewer actions, unsafe, or unresolved are reported as diagnostics.",
                    OfficeDiagnosticSeverity.Information,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["LinkCount"] = linkCount.ToString(CultureInfo.InvariantCulture)
                    });
            }

            int supplementalActionCount = source.Pages.Sum(static page => page.Annotations
                .Where(static annotation => string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase))
                .Sum(static annotation => annotation.AdditionalActions.Count + annotation.ChainedActions.Count));
            if (supplementalActionCount > 0) {
                AddWarning(
                    options,
                    "pdf-link-actions-not-reconstructed",
                    "LinkAnnotation/Actions",
                    "Additional and chained actions attached to PDF links were not copied into the editable Word document, including when the primary hyperlink was reconstructed.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["ActionCount"] = supplementalActionCount.ToString(CultureInfo.InvariantCulture)
                    });
            }
        }

        private static void ReportDocumentReconstructionBoundaries(PdfCore.PdfDocumentReadResult source, PdfWordExportOptions options) {
            ReportMetadataFidelity(source.Properties, source.SourceFidelityFacts.HasXmpMetadata, options);
            bool importsText = options.ImportHeadings || options.ImportParagraphs || options.ImportLists;
            bool reconstructsEditableContent = source.Pages.Any(page =>
                (importsText && page.TextBlocks.Count > 0) ||
                (options.ImportTables && page.Tables.Count > 0) ||
                (options.ImportsImages &&
                 page.Images.Any(image => PdfCore.PdfImagePlacementImportPolicy.HasVisiblePlacement(page, image)))) ||
                (options.IncludeFormFieldPlaceholders && source.FormWidgets.Count > 0);
            if (reconstructsEditableContent) {
                AddWarning(
                    options,
                    "pdf-editable-layout-reconstructed",
                    "Document",
                    "Editable Word output reconstructs document flow from PDF semantics; exact coordinates, pagination, grouping, and original authoring structure cannot be recovered reliably.",
                    OfficeDiagnosticSeverity.Information,
                    OfficeConversionLossKind.Approximation);
            }
            if (!options.ImportHeadings) {
                ReportDisabledSemanticFamily(
                    options,
                    "pdf-headings-not-imported",
                    "Document/Headings",
                    "PDF headings were not imported because ImportHeadings is false.",
                    "HeadingCount",
                    source.Pages.Sum(static page => page.Headings.Count));
            }
            if (!options.ImportParagraphs) {
                int paragraphCount = source.Pages.Sum(static page =>
                    page.Paragraphs.Count + page.TextBlocks.Count(static block =>
                        block.Kind is PdfCore.PdfLogicalElementKind.Header or
                            PdfCore.PdfLogicalElementKind.Footer or
                            PdfCore.PdfLogicalElementKind.Caption));
                ReportDisabledSemanticFamily(
                    options,
                    "pdf-paragraphs-not-imported",
                    "Document/Paragraphs",
                    "PDF paragraphs, headers, footers, captions, and footnotes were not imported because ImportParagraphs is false.",
                    "ParagraphLikeCount",
                    paragraphCount);
            }
            if (!options.ImportLists) {
                ReportDisabledSemanticFamily(
                    options,
                    "pdf-lists-not-imported",
                    "Document/Lists",
                    "PDF list items were not imported because ImportLists is false.",
                    "ListItemCount",
                    source.Pages.Sum(static page => page.ListItems.Count));
            }
            if (!importsText) {
                PdfCore.PdfTableExtractionScopeReport tableScope =
                    PdfCore.PdfLogicalTableAnalysis.AnalyzeExtractionScope(source);
                if (tableScope.NonTableTextBlockCount > 0) {
                    AddWarning(
                        options,
                        "pdf-text-content-not-imported",
                        "Document/Text",
                        "Visible PDF text outside detected tables was not imported because every editable text option is disabled.",
                        OfficeDiagnosticSeverity.Warning,
                        OfficeConversionLossKind.Omission,
                        new Dictionary<string, string> {
                            ["NonTableTextBlockCount"] = tableScope.NonTableTextBlockCount.ToString(CultureInfo.InvariantCulture)
                        });
                }
                if (tableScope.AnalysisTruncated) {
                    AddWarning(
                        options,
                        "pdf-table-scope-analysis-truncated",
                        "Document/Text",
                        "Bounded table-scope analysis ended before every visible text block could be classified as represented by a table.",
                        OfficeDiagnosticSeverity.Warning,
                        OfficeConversionLossKind.Approximation);
                }
            }
            if (!options.ImportTables) {
                ReportDisabledSemanticFamily(
                    options,
                    "pdf-tables-not-imported",
                    "Document/Tables",
                    "Detected PDF tables were not imported because ImportTables is false.",
                    "TableCount",
                    source.Pages.Sum(static page => page.Tables.Count));
            }
            int documentOnlyFormCount = source.SourceFidelityFacts.UnplacedFormFieldCount +
                (source.Catalog.HasAcroFormXfa ? 1 : 0);
            if (documentOnlyFormCount > 0) {
                AddWarning(
                    options,
                    "pdf-form-definitions-not-reconstructed",
                    "Document/Forms",
                    "PDF form definitions or widgets not attached to a page, including XFA content, are not reconstructed in editable Word output.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["Count"] = documentOnlyFormCount.ToString(CultureInfo.InvariantCulture),
                        ["FieldWithoutWidgetCount"] = source.SourceFidelityFacts.FieldWithoutWidgetCount.ToString(CultureInfo.InvariantCulture),
                        ["UnplacedFieldCount"] = source.SourceFidelityFacts.UnplacedFormFieldCount.ToString(CultureInfo.InvariantCulture),
                        ["HasAcroFormXfa"] = source.Catalog.HasAcroFormXfa ? "true" : "false"
                    });
            }
            if (source.Catalog.Bookmarks.Count > 0) {
                AddWarning(
                    options,
                    "pdf-outline-hierarchy-not-reconstructed",
                    "Document/Outlines",
                    "PDF outline hierarchy is retained as diagnostic source metadata; semantic Word import reconstructs supported destinations and links, not the viewer outline tree.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> { ["OutlineCount"] = source.Catalog.Bookmarks.Count.ToString(CultureInfo.InvariantCulture) });
            }
            ReportAttachmentsNotReconstructed(source.SourceFidelityFacts.AttachmentCount, options);
            if (source.Catalog.HasSecurityState) {
                AddWarning(options, "pdf-source-security-not-reconstructed", "Document/Security",
                    "PDF encryption, signature, permission, or revision state is not carried into the Word document.",
                    OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (source.Catalog.PageLabels.Count > 0) {
                AddWarning(options, "pdf-page-labels-not-reconstructed", "Document/PageLabels",
                    "PDF page-label rules are not carried into the Word document.",
                    OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.Omission);
            }
            if (source.SourceFidelityFacts.HasTaggedContent) {
                AddWarning(
                    options,
                    "pdf-tagged-structure-not-reconstructed",
                    "Document/StructTreeRoot",
                    "Readable PDF tagged-structure evidence informed the logical source model but was not copied as a Word accessibility structure tree.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["StructureElementCount"] = source.SourceFidelityFacts.StructureElementCount.ToString(CultureInfo.InvariantCulture),
                        ["MarkedContentReferenceCount"] = source.SourceFidelityFacts.MarkedContentReferenceCount.ToString(CultureInfo.InvariantCulture)
                    });
            }
            int optionalContentPageCount = source.Pages.Count(static page => page.HasOptionalContentUsage);
            if (optionalContentPageCount > 0) {
                AddWarning(
                    options,
                    "pdf-optional-content-groups-flattened",
                    "Document/OCProperties",
                    "PDF optional-content groups were flattened into the visible logical reconstruction; Word layer controls were not created.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["GroupCount"] = source.SourceFidelityFacts.OptionalContentGroupCount.ToString(CultureInfo.InvariantCulture),
                        ["PageCount"] = optionalContentPageCount.ToString(CultureInfo.InvariantCulture)
                    });
            }
            if (source.SourceFidelityFacts.CatalogActionCount > 0 || source.SourceFidelityFacts.HasOpenAction) {
                AddWarning(
                    options,
                    "pdf-catalog-actions-not-reconstructed",
                    "Document/CatalogActions",
                    "PDF document open and catalog actions were not copied into the editable Word document.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["CatalogActionCount"] = source.SourceFidelityFacts.CatalogActionCount.ToString(CultureInfo.InvariantCulture),
                        ["HasOpenAction"] = source.SourceFidelityFacts.HasOpenAction.ToString(CultureInfo.InvariantCulture)
                    });
            }
        }

        private static void ReportAttachmentsNotReconstructed(int count, PdfWordExportOptions options) {
            if (count <= 0) return;
            AddWarning(
                options,
                "pdf-attachments-not-reconstructed",
                "Document/Attachments",
                "PDF embedded files were not copied into the Word document.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> { ["AttachmentCount"] = count.ToString(CultureInfo.InvariantCulture) });
        }

        private static void ReportDisabledSemanticFamily(
            PdfWordExportOptions options,
            string code,
            string source,
            string message,
            string countName,
            int count) {
            if (count <= 0) return;
            AddWarning(
                options,
                code,
                source,
                message,
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> {
                    [countName] = count.ToString(CultureInfo.InvariantCulture)
                });
        }

        private static void ReportPageReconstructionBoundaries(PdfCore.PdfLogicalPage page, PdfWordExportOptions options, int carriedArtifactSpans) {
            int omittedArtifactSpans = page.OmittedArtifactTextSpanCount - carriedArtifactSpans;
            if (omittedArtifactSpans > 0) {
                AddWarning(
                    options,
                    "pdf-artifact-text-omitted",
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Artifacts",
                    "Text marked as a PDF artifact (running headers, footers or page numbers) was not imported. Set ReadOptions.IncludeArtifactText to keep it.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["ArtifactTextSpanCount"] = omittedArtifactSpans.ToString(CultureInfo.InvariantCulture)
                    });
            }

            if (PdfCore.PdfLogicalPage.DescribeUnknownText(new[] { page }) is { } unknownText) {
                AddWarning(
                    options,
                    PdfCore.PdfLogicalPage.UnknownTextCode,
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Text",
                    unknownText,
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission);
            }

            if (options.ImportTables && PdfCore.PdfLogicalPage.DescribeSkippedTableBorders(new[] { page }) is { } skippedBorders) {
                AddWarning(
                    options,
                    PdfCore.PdfLogicalPage.SkippedTableBordersCode,
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Tables",
                    skippedBorders,
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Approximation);
            }

            if (page.VectorPrimitiveCount > 0) {
                bool representedByImportedTableSemantics = options.ImportTables &&
                    page.Tables.Count > 0 &&
                    page.UnrepresentedVectorPrimitiveCount == 0;
                AddWarning(
                    options,
                    "pdf-vector-graphics-reconstructed-semantically",
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Vectors",
                    "PDF vector primitives are not projected as editable Word shapes; only primitives proven to be represented table borders are treated as reconstructed semantics.",
                    representedByImportedTableSemantics
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                    representedByImportedTableSemantics
                        ? OfficeConversionLossKind.None
                        : OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> {
                        ["VectorPrimitiveCount"] = page.VectorPrimitiveCount.ToString(CultureInfo.InvariantCulture),
                        ["UnrepresentedVectorPrimitiveCount"] = page.UnrepresentedVectorPrimitiveCount.ToString(CultureInfo.InvariantCulture)
                    });
            }

            int annotationCount = page.Annotations.Count(static annotation =>
                !string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(annotation.Subtype, "Widget", StringComparison.OrdinalIgnoreCase));
            if (annotationCount > 0) {
                AddWarning(
                    options,
                    "pdf-annotations-not-reconstructed",
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Annotations",
                    "Non-link PDF annotations are retained in source diagnostics but are not reconstructed as editable Word comments or drawing objects.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> { ["AnnotationCount"] = annotationCount.ToString(CultureInfo.InvariantCulture) });
            }
            if (page.PageActions.Count > 0) {
                AddWarning(
                    options,
                    "pdf-page-actions-not-reconstructed",
                    "Page " + page.PageNumber.ToString(CultureInfo.InvariantCulture) + "/Actions",
                    "PDF page actions and chained actions are not copied into the editable Word document.",
                    OfficeDiagnosticSeverity.Warning,
                    OfficeConversionLossKind.Omission,
                    new Dictionary<string, string> { ["PageActionCount"] = page.PageActions.Count.ToString(CultureInfo.InvariantCulture) });
            }
        }

        private static void CopyMetadata(PdfCore.PdfDocumentProperties source, WordDocument target) {
            target.Properties.Title = source.Title == null ? null : ToWordText(source.Title);
            target.Properties.Author = source.Author == null ? null : ToWordText(source.Author);
            target.Properties.Subject = source.Subject == null ? null : ToWordText(source.Subject);
            target.Properties.Keywords = source.Keywords == null ? null : ToWordText(source.Keywords);
        }


        private static void ReportMetadataFidelity(
            PdfCore.PdfDocumentProperties source,
            bool hasXmpMetadata,
            PdfWordExportOptions options) {
            int copiedFieldOmissionCount = 0;
            if (!options.IncludeMetadata) {
                if (!string.IsNullOrWhiteSpace(source.Title)) copiedFieldOmissionCount++;
                if (!string.IsNullOrWhiteSpace(source.Author)) copiedFieldOmissionCount++;
                if (!string.IsNullOrWhiteSpace(source.Subject)) copiedFieldOmissionCount++;
                if (!string.IsNullOrWhiteSpace(source.Keywords)) copiedFieldOmissionCount++;
            }
            int unsupportedFieldCount = 0;
            if (source.Created.HasValue) unsupportedFieldCount++;
            if (source.Modified.HasValue) unsupportedFieldCount++;
            if (source.TrappingStatus.HasValue) unsupportedFieldCount++;
            if (!string.IsNullOrWhiteSpace(source.PdfXVersion)) unsupportedFieldCount++;
            if (!string.IsNullOrWhiteSpace(source.PdfXConformance)) unsupportedFieldCount++;
            if (hasXmpMetadata) unsupportedFieldCount++;
            int count = copiedFieldOmissionCount + unsupportedFieldCount;
            if (count == 0) return;
            AddWarning(
                options,
                "pdf-metadata-not-imported",
                "Document/Metadata",
                options.IncludeMetadata
                    ? "PDF metadata outside Word's title, author, subject, and keyword fields was not reconstructed."
                    : "PDF metadata was not copied because IncludeMetadata is false or the source fields have no supported Word mapping.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                new Dictionary<string, string> {
                    ["PropertyCount"] = count.ToString(CultureInfo.InvariantCulture),
                    ["UnsupportedPropertyCount"] = unsupportedFieldCount.ToString(CultureInfo.InvariantCulture)
                });
        }

        private static void AddWarning(
            PdfWordExportOptions options,
            string code,
            string source,
            string message,
            OfficeDiagnosticSeverity severity,
            IReadOnlyDictionary<string, string>? details = null) =>
            AddWarning(options, code, source, message, severity, lossKind: null, details);

        private static void AddWarning(
            PdfWordExportOptions options,
            string code,
            string source,
            string message,
            OfficeDiagnosticSeverity severity,
            OfficeConversionLossKind? lossKind,
            IReadOnlyDictionary<string, string>? details = null) {
            options.Report.Add(new PdfCore.PdfConversionWarning(
                ConverterName,
                code,
                source,
                message,
                severity,
                lossKind ?? (severity == OfficeDiagnosticSeverity.Error
                    ? OfficeConversionLossKind.Failure
                    : severity == OfficeDiagnosticSeverity.Information
                        ? OfficeConversionLossKind.None
                        : OfficeConversionLossKind.Approximation),
                details: details));
        }
    }
}
