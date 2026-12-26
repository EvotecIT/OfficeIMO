using OfficeIMO.GoogleWorkspace;

namespace OfficeIMO.Word.GoogleDocs {
    internal static class GoogleDocsPlanBuilder {
        internal static GoogleDocsTranslationPlan Build(WordDocument document, GoogleDocsSaveOptions options) {
            var report = new TranslationReport();
            var plan = new GoogleDocsTranslationPlan(report) {
                SectionCount = document.Sections.Count,
                ParagraphCount = document.Paragraphs.Count,
                TableCount = document.Tables.Count,
                NestedTableCount = Math.Max(0, document.TablesIncludingNestedTables.Count - document.Tables.Count),
                ListCount = document.Lists.Count,
                ImageCount = document.Images.Count,
                ChartCount = document.Charts.Count,
                CommentCount = document.Comments.Count,
                FootnoteCount = document.Footnotes.Count,
                WatermarkCount = document.Watermarks.Count,
                SmartArtCount = document.SmartArts.Count,
                ShapeCount = document.Shapes.Count,
                TextBoxCount = document.TextBoxes.Count,
                EmbeddedObjectCount = document.EmbeddedObjects.Count,
                StructuredDocumentTagCount = document.StructuredDocumentTags.Count,
                CheckBoxCount = document.CheckBoxes.Count,
                DatePickerCount = document.DatePickers.Count,
                DropDownListCount = document.DropDownLists.Count,
                ComboBoxCount = document.ComboBoxes.Count,
                EquationCount = document.ParagraphsEquations.Count,
            };

            foreach (var section in document.Sections) {
                if (section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default) != null) plan.HeaderCount++;
                if (section.PageSetup.GetHeader(OfficeHeaderFooterKind.Even) != null) plan.HeaderCount++;
                if (section.PageSetup.GetHeader(OfficeHeaderFooterKind.First) != null) plan.HeaderCount++;
                if (section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) != null) plan.FooterCount++;
                if (section.PageSetup.GetFooter(OfficeHeaderFooterKind.Even) != null) plan.FooterCount++;
                if (section.PageSetup.GetFooter(OfficeHeaderFooterKind.First) != null) plan.FooterCount++;
            }

            plan.RequiresIndexAwareSections = plan.SectionCount > 1 || plan.HeaderCount > 0 || plan.FooterCount > 0 || plan.FootnoteCount > 0 || document.Endnotes.Count > 0;

            if (plan.ShapeCount > 0 || plan.TextBoxCount > 0) {
                AddUnsupported(
                    report,
                    "FloatingLayout",
                    "DOCS.FLOATING_CONTENT",
                    plan.ShapeCount + plan.TextBoxCount,
                    options.FallbackFor(options.UnsupportedFeatures.FloatingContent),
                    "floating shapes and text boxes",
                    RasterizeUnavailable(options));
            }

            if (plan.ChartCount > 0) {
                AddUnsupported(report, "Charts", "DOCS.CHART", plan.ChartCount, options.FallbackFor(options.UnsupportedFeatures.Charts), "Word charts", RasterizeUnavailable(options));
            }

            if (plan.SmartArtCount > 0) {
                AddUnsupported(report, "SmartArt", "DOCS.SMART_ART", plan.SmartArtCount, options.FallbackFor(options.UnsupportedFeatures.SmartArt), "SmartArt objects", RasterizeUnavailable(options));
            }

            if (plan.StructuredDocumentTagCount > 0 || plan.CheckBoxCount > 0 || plan.DatePickerCount > 0 || plan.DropDownListCount > 0 || plan.ComboBoxCount > 0) {
                int contentControlCount = plan.StructuredDocumentTagCount + plan.CheckBoxCount + plan.DatePickerCount + plan.DropDownListCount + plan.ComboBoxCount;
                AddUnsupported(report, "ContentControls", "DOCS.CONTENT_CONTROL", contentControlCount, options.FallbackFor(options.UnsupportedFeatures.ContentControls), "Word content controls", RasterizeUnavailable(options));
            }

            if (plan.EmbeddedObjectCount > 0) {
                AddUnsupported(report, "EmbeddedObjects", "DOCS.EMBEDDED_OBJECT", plan.EmbeddedObjectCount, options.FallbackFor(options.UnsupportedFeatures.EmbeddedObjects), "embedded OLE objects", RasterizeUnavailable(options));
            }

            if (plan.WatermarkCount > 0) {
                AddUnsupported(report, "Watermarks", "DOCS.WATERMARK", plan.WatermarkCount, options.FallbackFor(options.UnsupportedFeatures.Watermarks), "watermarks", RasterizeUnavailable(options));
            }

            if (plan.CommentCount > 0) {
                if (options.Comments == GoogleDocsCommentMode.UnanchoredDriveComments) {
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        "Comments",
                        $"{plan.CommentCount} Word comment(s) will be created as unanchored Drive comments because Google editors do not honor Drive API anchors.",
                        code: "DOCS.COMMENT.UNANCHORED",
                        action: TranslationAction.Flatten,
                        count: plan.CommentCount);
                } else {
                    AddUnsupported(report, "Comments", "DOCS.COMMENT", plan.CommentCount, options.FallbackFor(options.UnsupportedFeatures.Comments), "comments");
                }
            }

            if (plan.EquationCount > 0) {
                AddUnsupported(report, "Equations", "DOCS.EQUATION", plan.EquationCount, options.FallbackFor(options.UnsupportedFeatures.Equations), "equations", RasterizeUnavailable(options),
                    "they are written as text on one line.");
            }

            if (plan.ImageCount > 0) {
                report.Add(
                    options.InlineImageMode == GoogleDocsInlineImageMode.Placeholder ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                    "InlineImages",
                    options.InlineImageMode == GoogleDocsInlineImageMode.Placeholder
                        ? "Inline images will remain readable placeholders because temporary public Drive staging was not explicitly enabled."
                        : "Inline images use temporary public Drive staging with no automatic expiry. The exporter attempts deletion after Google Docs fetches them; inspect cleanup failures because a file can remain public.",
                    code: options.InlineImageMode == GoogleDocsInlineImageMode.Placeholder
                        ? "DOCS.IMAGE.STAGING_DISABLED"
                        : "DOCS.IMAGE.TEMPORARY_PUBLIC_LEASE",
                    action: options.InlineImageMode == GoogleDocsInlineImageMode.Placeholder
                        ? TranslationAction.Skip
                        : TranslationAction.Preserve,
                    count: plan.ImageCount);
            }

            if (plan.NestedTableCount > 0) {
                report.Add(OfficeDiagnosticSeverity.Warning, "NestedTables",
                    $"The document contains {plan.NestedTableCount} nested table(s); the text of their cells is written as paragraphs of the cell that holds them.",
                    code: "DOCS.NESTED_TABLE.FLATTENED", action: TranslationAction.Flatten, count: plan.NestedTableCount);
            }

            int endnoteCount = document.Endnotes.Count;
            if (endnoteCount > 0) {
                report.Add(OfficeDiagnosticSeverity.Warning, "Endnotes",
                    $"The document contains {endnoteCount} endnote(s); Google Docs has footnotes only, so they are written as footnotes.",
                    code: "DOCS.ENDNOTE.FLATTENED", action: TranslationAction.Flatten, count: endnoteCount);
            }

            return plan;
        }

        private const string LeaseRequired =
            "Rasterizing {0} requires InlineImageMode=TemporaryPublicDriveLease so Google Docs can fetch the rendered image safely.";

        // Null when the content can be rasterized; otherwise why not, with {0} for the content.
        private static string? RasterizeUnavailable(GoogleDocsSaveOptions options) =>
            options.InlineImageMode != GoogleDocsInlineImageMode.TemporaryPublicDriveLease ? LeaseRequired
            : options.PageRenderer == null
                ? "Rasterizing {0} needs a page renderer. Set GoogleDocsSaveOptions.PageRenderer, for example to document.ToImages from the OfficeIMO.Word.Pdf package."
                : null;

        private static void AddUnsupported(
            TranslationReport report,
            string feature,
            string codePrefix,
            int count,
            UnsupportedFeatureMode? mode,
            string description,
            string? rasterizeUnavailable = LeaseRequired,
            string flattened = "a readable fallback notice will be inserted in the Google document.") {
            switch (mode) {
                case null:
                    report.Add(
                        OfficeDiagnosticSeverity.Error,
                        feature,
                        $"The document contains {count} {description}, and LossPolicy is Fail, which refuses content Google Docs cannot hold natively.",
                        code: codePrefix + ".UNSUPPORTED",
                        action: TranslationAction.Fail,
                        count: count);
                    break;
                case UnsupportedFeatureMode.Skip:
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        feature,
                        $"The document contains {count} {description}; the current Google Docs exporter will skip them.",
                        code: codePrefix + ".SKIPPED",
                        action: TranslationAction.Skip,
                        count: count);
                    break;
                case UnsupportedFeatureMode.Flatten:
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        feature,
                        $"The document contains {count} {description}; {flattened}",
                        code: codePrefix + ".FLATTENED",
                        action: TranslationAction.Flatten,
                        count: count);
                    break;
                case UnsupportedFeatureMode.Rasterize when rasterizeUnavailable == null:
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        feature,
                        $"The document contains {count} {description}; PNG images of the document's pages will be added through a temporary Drive lease.",
                        code: codePrefix + ".RASTERIZED",
                        action: TranslationAction.Rasterize,
                        count: count);
                    break;
                case UnsupportedFeatureMode.Rasterize:
                    report.Add(
                        OfficeDiagnosticSeverity.Error,
                        feature,
                        string.Format(System.Globalization.CultureInfo.InvariantCulture, rasterizeUnavailable, description),
                        code: codePrefix + ".FALLBACK_UNAVAILABLE",
                        action: TranslationAction.Fail,
                        count: count);
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(mode));
            }
        }
    }
}
