using OfficeIMO.Drawing;
using OfficeIMO.Markdown;

namespace OfficeIMO.OneNote.Markdown;

/// <summary>One loss or compatibility diagnostic produced by semantic OneNote-to-Markdown projection.</summary>
public sealed class OneNoteMarkdownDiagnostic {
    internal OneNoteMarkdownDiagnostic(string code, OneNoteDiagnosticSeverity severity, string source, string message,
        OfficeConversionLossKind? lossKind = null) {
        Code = code;
        Severity = severity;
        Source = source;
        Message = message;
        LossKind = lossKind;
    }

    /// <summary>Stable diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Diagnostic severity.</summary>
    public OneNoteDiagnosticSeverity Severity { get; }

    /// <summary>Notebook, section, page, or source path associated with the diagnostic.</summary>
    public string Source { get; }

    /// <summary>Human-readable diagnostic message.</summary>
    public string Message { get; }

    internal OfficeConversionLossKind? LossKind { get; }
}

/// <summary>A Markdown document paired with explicit semantic-projection diagnostics.</summary>
internal sealed class OneNoteMarkdownConversionResult : OfficeConversionResult<MarkdownDocument> {
    /// <summary>Gets the typed conversion report.</summary>
    public new OneNoteMarkdownConversionReport Report => (OneNoteMarkdownConversionReport)base.Report;

    internal OneNoteMarkdownConversionResult(MarkdownDocument value, IReadOnlyList<OneNoteMarkdownDiagnostic> diagnostics)
        : base(value, new OneNoteMarkdownConversionReport(diagnostics)) { }

    /// <summary>Source and projection diagnostics captured for this operation.</summary>
    public IReadOnlyList<OneNoteMarkdownDiagnostic> Diagnostics => Report.NativeDiagnostics;

}

/// <summary>OneNote-to-Markdown semantic-projection diagnostics captured for one operation.</summary>
public sealed class OneNoteMarkdownConversionReport : OfficeConversionReport {
    internal OneNoteMarkdownConversionReport(IReadOnlyList<OneNoteMarkdownDiagnostic> diagnostics) {
        NativeDiagnostics = Array.AsReadOnly((diagnostics ?? throw new ArgumentNullException(nameof(diagnostics))).ToArray());
        FidelityDiagnostics = Array.AsReadOnly(NativeDiagnostics.Select(static diagnostic =>
            new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.Source,
                "OfficeIMO.OneNote.Markdown",
                GetLossKind(diagnostic))).ToArray());
    }

    /// <summary>Source and projection diagnostics in discovery order.</summary>
    public IReadOnlyList<OneNoteMarkdownDiagnostic> NativeDiagnostics { get; }

    /// <summary>Category-preserving conversion diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }

    /// <summary>True when projection reported an approximation, omission, or error.</summary>
    public override bool HasLoss => NativeDiagnostics.Any(static diagnostic =>
        diagnostic.Severity != OneNoteDiagnosticSeverity.Information);

    /// <summary>Throws when projection reported possible content loss.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("OneNote-to-Markdown conversion reported one or more lossy mappings.", this);

    private static OfficeConversionLossKind GetLossKind(OneNoteMarkdownDiagnostic diagnostic) {
        if (diagnostic.LossKind.HasValue) {
            return diagnostic.LossKind.Value;
        }
        if (diagnostic.Severity == OneNoteDiagnosticSeverity.Information) {
            return OfficeConversionLossKind.None;
        }
        if (diagnostic.Severity != OneNoteDiagnosticSeverity.Warning) {
            return OfficeConversionLossKind.Failure;
        }
        return diagnostic.Code switch {
            "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER" => OfficeConversionLossKind.Omission,
            "ONENOTE_MARKDOWN_OPAQUE_CONTENT_OMITTED" => OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };
    }
}

internal static class OneNoteMarkdownDiagnosticCollector {
    internal static IReadOnlyList<OneNoteMarkdownDiagnostic> Collect(OneNoteSection section, OneNoteMarkdownExportOptions options, ISet<OneNoteBinaryElement> resolvedAssets) {
        var diagnostics = new List<OneNoteMarkdownDiagnostic>();
        AddSourceDiagnostics(diagnostics, section.Diagnostics, SourceName(section.Name, "OneNote section"));
        AddOpaqueDiagnostic(diagnostics, section.UnknownObjects.Count, SourceName(section.Name, "OneNote section"));
        foreach (OneNotePage page in section.Pages) InspectPage(diagnostics, page, options, resolvedAssets);
        return diagnostics.AsReadOnly();
    }

    internal static IReadOnlyList<OneNoteMarkdownDiagnostic> Collect(OneNoteNotebook notebook, OneNoteMarkdownExportOptions options, ISet<OneNoteBinaryElement> resolvedAssets) {
        var diagnostics = new List<OneNoteMarkdownDiagnostic>();
        AddSourceDiagnostics(diagnostics, notebook.Diagnostics, SourceName(notebook.Name, "OneNote notebook"));
        AddOpaqueDiagnostic(diagnostics, notebook.UnknownObjects.Count, SourceName(notebook.Name, "OneNote notebook"));
        foreach (OneNoteSection section in notebook.Sections) InspectSection(diagnostics, section, options, resolvedAssets);
        foreach (OneNoteSectionGroup group in notebook.SectionGroups) InspectGroup(diagnostics, group, options, resolvedAssets);
        return diagnostics.AsReadOnly();
    }

    private static void InspectGroup(List<OneNoteMarkdownDiagnostic> diagnostics, OneNoteSectionGroup group, OneNoteMarkdownExportOptions options, ISet<OneNoteBinaryElement> resolvedAssets) {
        string source = SourceName(group.Name, "Section group");
        AddOpaqueDiagnostic(diagnostics, group.UnknownObjects.Count, source);
        foreach (OneNoteSection section in group.Sections) InspectSection(diagnostics, section, options, resolvedAssets);
        foreach (OneNoteSectionGroup child in group.SectionGroups) InspectGroup(diagnostics, child, options, resolvedAssets);
    }

    private static void InspectSection(List<OneNoteMarkdownDiagnostic> diagnostics, OneNoteSection section, OneNoteMarkdownExportOptions options, ISet<OneNoteBinaryElement> resolvedAssets) {
        string source = SourceName(section.Name, "OneNote section");
        AddSourceDiagnostics(diagnostics, section.Diagnostics, source);
        AddOpaqueDiagnostic(diagnostics, section.UnknownObjects.Count, source);
        foreach (OneNotePage page in section.Pages) InspectPage(diagnostics, page, options, resolvedAssets);
    }

    private static void InspectPage(List<OneNoteMarkdownDiagnostic> diagnostics, OneNotePage page, OneNoteMarkdownExportOptions options, ISet<OneNoteBinaryElement> resolvedAssets) {
        string source = SourceName(page.Title, "Untitled page");
        AddSourceDiagnostics(diagnostics, page.Diagnostics, source);
        AddOpaqueDiagnostic(diagnostics, page.UnknownObjects.Count, source);

        var state = new PageProjectionState();
        foreach (OneNoteElement element in OneNoteInkGroups.Group(page.Outlines.Cast<OneNoteElement>().Concat(page.DirectContent))) InspectElement(element, options, resolvedAssets, state);
        if (page.Width.HasValue || page.Height.HasValue) state.HasPositionedLayout = true;

        if (state.HasPositionedLayout) {
            diagnostics.Add(new OneNoteMarkdownDiagnostic(
                "ONENOTE_MARKDOWN_CANVAS_FLATTENED",
                OneNoteDiagnosticSeverity.Warning,
                source,
                "Free-form OneNote canvas placement was flattened into semantic document order."));
        }
        if (state.PlaceholderAssetCount > 0) {
            diagnostics.Add(new OneNoteMarkdownDiagnostic(
                "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER",
                OneNoteDiagnosticSeverity.Warning,
                source,
                state.PlaceholderAssetCount + " image or binary asset(s) were represented by readable placeholders because no payload URI was resolved."));
        }
        if (state.LinkedBinaryCount > 0) {
            diagnostics.Add(new OneNoteMarkdownDiagnostic(
                "ONENOTE_MARKDOWN_BINARY_LINK_ONLY",
                OneNoteDiagnosticSeverity.Warning,
                source,
                state.LinkedBinaryCount + " attachment, recording, or ink payload(s) were projected as links rather than embedded page content."));
        }
        if (state.SimplifiedFormattingCount > 0) {
            diagnostics.Add(new OneNoteMarkdownDiagnostic(
                "ONENOTE_MARKDOWN_FORMATTING_SIMPLIFIED",
                OneNoteDiagnosticSeverity.Warning,
                source,
                state.SimplifiedFormattingCount + " formatted content item(s) use styling or metadata that Markdown cannot preserve faithfully."));
        }
        AddOpaqueDiagnostic(diagnostics, state.OpaqueItemCount, source);

        if (options.IncludeConflictPages) {
            foreach (OneNotePage conflict in page.ConflictPages) InspectPage(diagnostics, conflict, options, resolvedAssets);
        }
        if (options.IncludeVersionHistory) {
            foreach (OneNotePage version in page.VersionHistory) InspectPage(diagnostics, version, options, resolvedAssets);
        }
    }

    private static void InspectElement(OneNoteElement element, OneNoteMarkdownExportOptions options, ISet<OneNoteBinaryElement> resolvedAssets, PageProjectionState state) {
        OneNoteLayout? layout = element.Layout;
        if (layout != null && (layout.X.HasValue || layout.Y.HasValue || layout.Width.HasValue || layout.Height.HasValue)) {
            state.HasPositionedLayout = true;
        }
        state.OpaqueItemCount += element.UnknownProperties.Count;
        if (element.Author != null || HasUnrepresentedTags(element)) state.SimplifiedFormattingCount++;

        if (element is OneNoteOutline outline) {
            foreach (OneNoteElement child in OneNoteInkGroups.Group(outline.Children)) InspectElement(child, options, resolvedAssets, state);
        } else if (element is OneNoteParagraph paragraph) {
            if (paragraph.Style.Alignment.HasValue || paragraph.Style.SpaceBefore.HasValue || paragraph.Style.SpaceAfter.HasValue || paragraph.Style.ExactLineSpacing.HasValue) {
                state.SimplifiedFormattingCount++;
            }
            foreach (OneNoteTextRun run in paragraph.Runs) {
                OneNoteTextStyle style = run.Style;
                if (!string.IsNullOrWhiteSpace(style.FontFamily) || style.FontSize.HasValue || style.ColorArgb.HasValue ||
                    style.HighlightColorArgb.HasValue || style.Underline == true || style.Superscript == true || style.Subscript == true) {
                    state.SimplifiedFormattingCount++;
                }
                state.OpaqueItemCount += run.UnknownProperties.Count;
            }
            foreach (OneNoteElement child in OneNoteInkGroups.Group(paragraph.Children)) InspectElement(child, options, resolvedAssets, state);
        } else if (element is OneNoteTable table) {
            foreach (OneNoteTableRow row in table.Rows) {
                foreach (OneNoteTableCell cell in row.Cells) {
                    if (cell.ShadingColorArgb.HasValue) state.SimplifiedFormattingCount++;
                    state.OpaqueItemCount += cell.UnknownProperties.Count;
                    foreach (OneNoteElement child in OneNoteInkGroups.Group(cell.Content)) InspectElement(child, options, resolvedAssets, state);
                }
            }
        } else if (element is OneNoteBinaryElement binary) {
            bool resolved = resolvedAssets.Contains(binary);
            if (!resolved) state.PlaceholderAssetCount++;
            else if (binary is not OneNoteImage && binary is not OneNoteInk) state.LinkedBinaryCount++;
        }
    }

    // Paragraph tags project to task syntax and symbols; due dates, exact tag colors, custom labels behind a symbol and tags on other content do not.
    private static bool HasUnrepresentedTags(OneNoteElement element) {
        if (element.Tags.Count == 0) return false;
        if (element is not OneNoteParagraph) return true;
        return element.Tags.Any(static tag => tag.DueUtc.HasValue || tag.HighlightColorArgb.HasValue || tag.TextColorArgb.HasValue || HasHiddenLabel(tag));
    }

    // A custom tag emitted as its icon symbol or task box drops its label. Built-in tags keep their meaning
    // through the symbol even when OneNote stores a localized label.
    private static bool HasHiddenLabel(OneNoteTag tag) =>
        tag.Kind == OneNoteTagKind.Custom && tag.Symbol != null && !string.IsNullOrWhiteSpace(tag.Label);

    private static void AddSourceDiagnostics(List<OneNoteMarkdownDiagnostic> target, IEnumerable<OneNoteDiagnostic> sourceDiagnostics, string fallbackSource) {
        foreach (OneNoteDiagnostic diagnostic in sourceDiagnostics) {
            target.Add(new OneNoteMarkdownDiagnostic(
                string.IsNullOrWhiteSpace(diagnostic.Code) ? "ONENOTE_SOURCE_DIAGNOSTIC" : diagnostic.Code,
                diagnostic.Severity,
                string.IsNullOrWhiteSpace(diagnostic.SourcePath) ? fallbackSource : diagnostic.SourcePath!,
                diagnostic.Message,
                ResolveSourceLossKind(diagnostic)));
        }
    }

    private static OfficeConversionLossKind? ResolveSourceLossKind(OneNoteDiagnostic diagnostic) {
        if (diagnostic.LossKind != OfficeConversionLossKind.None) {
            return diagnostic.LossKind;
        }
        return diagnostic.Code switch {
            "ONENOTE_SECTION_READ" => OfficeConversionLossKind.Omission,
            "ONENOTE_PACKAGE_SECTION_READ" => OfficeConversionLossKind.Omission,
            "ONENOTE_TOC_SECTION_MISSING" => OfficeConversionLossKind.Omission,
            "ONENOTE_TOC_GROUP_MISSING" => OfficeConversionLossKind.Omission,
            "ONENOTE_TOC_STREAM_METADATA_ONLY" => OfficeConversionLossKind.Omission,
            "ONENOTE_TOC_PATH" => OfficeConversionLossKind.Omission,
            _ => null
        };
    }

    private static void AddOpaqueDiagnostic(List<OneNoteMarkdownDiagnostic> diagnostics, int count, string source) {
        if (count <= 0) return;
        diagnostics.Add(new OneNoteMarkdownDiagnostic(
            "ONENOTE_MARKDOWN_OPAQUE_CONTENT_OMITTED",
            OneNoteDiagnosticSeverity.Warning,
            source,
            count + " opaque or unknown source item(s) cannot be represented by semantic Markdown."));
    }

    private static string SourceName(string? value, string fallback) => string.IsNullOrWhiteSpace(value) ? fallback : value!;

    private sealed class PageProjectionState {
        internal bool HasPositionedLayout { get; set; }
        internal int PlaceholderAssetCount { get; set; }
        internal int LinkedBinaryCount { get; set; }
        internal int SimplifiedFormattingCount { get; set; }
        internal int OpaqueItemCount { get; set; }
    }
}
