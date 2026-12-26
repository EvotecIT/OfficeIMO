using OfficeIMO.OpenXml.Internal;
using System.Security.Cryptography;
using System.Text;
using System.Globalization;
using OfficeIMO.GoogleWorkspace;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.GoogleSlides {
    /// <summary>One classified difference between a PowerPoint source and Google presentation.</summary>
    public sealed class GoogleSlidesDiffItem {
        /// <summary>Creates a difference with its classification, semantic path, and explanation.</summary>
        public GoogleSlidesDiffItem(GoogleWorkspaceDiffKind kind, string path, string message) { Kind = kind; Path = path; Message = message; }
        /// <summary>Gets whether the change is local, remote, conflicting, or lossy.</summary>
        public GoogleWorkspaceDiffKind Kind { get; }
        /// <summary>Gets the semantic path of the changed item.</summary>
        public string Path { get; }
        /// <summary>Gets the human-readable reason for the classification.</summary>
        public string Message { get; }
    }
    /// <summary>Caller-persisted revision and content fingerprints used as a three-way comparison baseline.</summary>
    /// <remarks>Use <see cref="GoogleSlidesDiffPlanner.CreateCheckpoint"/> to establish a versioned baseline after synchronization.</remarks>
    public sealed class GoogleSlidesSyncCheckpoint {
        /// <summary>Gets or sets the content-hash format version; zero denotes an unversioned legacy checkpoint.</summary>
        /// <remarks>Unversioned checkpoints cannot be safely compared with culture-invariant hashes and are rejected.</remarks>
        public int HashFormatVersion { get; set; }
        /// <summary>Gets or sets the previously observed Slides revision identifier.</summary>
        public string? RevisionId { get; set; }
        /// <summary>Gets or sets the previously observed Drive version.</summary>
        public long? DriveVersion { get; set; }
        /// <summary>Gets the mutable map of semantic paths to source content hashes.</summary>
        public IDictionary<string, string> ContentHashes { get; } = new Dictionary<string, string>(StringComparer.Ordinal);
    }
    /// <summary>Remote metadata, classified content differences, and import notices.</summary>
    public sealed class GoogleSlidesDiffPlan {
        internal GoogleSlidesDiffPlan(GooglePresentationReference remote, IReadOnlyList<GoogleSlidesDiffItem> items, TranslationReport report) { Remote = remote; Items = items; Report = report; }
        /// <summary>Gets the remote presentation reference observed during planning.</summary>
        public GooglePresentationReference Remote { get; }
        /// <summary>Gets the classified differences in semantic-path order, followed by import and revision notices.</summary>
        public IReadOnlyList<GoogleSlidesDiffItem> Items { get; }
        /// <summary>Gets fidelity notices produced while importing the remote presentation.</summary>
        public TranslationReport Report { get; }
        /// <summary>Gets whether any content path was classified as a conflict.</summary>
        public bool HasConflicts => Items.Any(item => item.Kind == GoogleWorkspaceDiffKind.Conflict);
        /// <summary>Gets whether remote import produced a lossy-action item.</summary>
        public bool HasLossyActions => Items.Any(item => item.Kind == GoogleWorkspaceDiffKind.LossyAction);
        /// <summary>Gets whether the plan has neither conflicts nor report errors.</summary>
        /// <remarks>This is advisory; it does not approve loss or perform a write.</remarks>
        public bool CanApply => !HasConflicts && !Report.HasErrors;
    }
    /// <summary>Builds fingerprints and compares local and remote slide content.</summary>
    public static class GoogleSlidesDiffPlanner {
        private const int CurrentHashFormatVersion = 1;

        /// <summary>Captures the source presentation's current content hashes and optional observed remote revision.</summary>
        /// <remarks>Persist the checkpoint only at a point where it accurately represents the synchronized baseline.</remarks>
        public static GoogleSlidesSyncCheckpoint CreateCheckpoint(PowerPointDocument presentation, string? revisionId = null, long? driveVersion = null) {
            ArgumentNullException.ThrowIfNull(presentation);
            var checkpoint = new GoogleSlidesSyncCheckpoint { HashFormatVersion = CurrentHashFormatVersion, RevisionId = revisionId, DriveVersion = driveVersion };
            foreach (KeyValuePair<string, string> pair in Hashes(presentation)) checkpoint.ContentHashes[pair.Key] = pair.Value;
            return checkpoint;
        }
        /// <summary>Imports the remote presentation natively and compares it with the source and optional baseline.</summary>
        /// <remarks>Unversioned or unsupported checkpoints are rejected before contacting Google. Import warnings are classified as lossy actions. A changed remote revision or Drive version is reported when both old and current values are available.</remarks>
        public static async Task<GoogleSlidesDiffPlan> BuildAsync(PowerPointDocument source, string presentationId, GoogleWorkspaceSession session, GoogleSlidesSyncCheckpoint? checkpoint = null, CancellationToken cancellationToken = default) {
            ValidateCheckpoint(checkpoint);
            GoogleSlidesImportResult imported = await new GoogleSlidesImporter().ImportAsync(presentationId, session, new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native }, cancellationToken).ConfigureAwait(false);
            using (imported.Document) {
                List<GoogleSlidesDiffItem> items = Compare(Hashes(source), Hashes(imported.Document), checkpoint);
                foreach (TranslationNotice notice in imported.Report.Notices.Where(notice => notice.Severity >= OfficeDiagnosticSeverity.Warning)) items.Add(new GoogleSlidesDiffItem(GoogleWorkspaceDiffKind.LossyAction, notice.TargetId ?? notice.Feature, notice.Message));
                if (checkpoint?.RevisionId != null && imported.Source.RevisionId != null && !string.Equals(checkpoint.RevisionId, imported.Source.RevisionId, StringComparison.Ordinal)) items.Add(new GoogleSlidesDiffItem(GoogleWorkspaceDiffKind.RemoteChange, "presentation/revision", "The Google presentation revision changed after the checkpoint."));
                if (checkpoint?.DriveVersion != null && imported.Source.DriveVersion != null && checkpoint.DriveVersion != imported.Source.DriveVersion) items.Add(new GoogleSlidesDiffItem(GoogleWorkspaceDiffKind.RemoteChange, "presentation/driveVersion", "The Google presentation Drive version changed after the checkpoint."));
                return new GoogleSlidesDiffPlan(imported.Source, items, imported.Report);
            }
        }
        internal static List<GoogleSlidesDiffItem> Compare(IReadOnlyDictionary<string, string> source, IReadOnlyDictionary<string, string> remote, GoogleSlidesSyncCheckpoint? checkpoint) {
            ValidateCheckpoint(checkpoint);
            var result = new List<GoogleSlidesDiffItem>();
            foreach (string path in source.Keys.Concat(remote.Keys).Concat(checkpoint?.ContentHashes.Keys ?? Array.Empty<string>()).Distinct(StringComparer.Ordinal).OrderBy(path => path, StringComparer.Ordinal)) {
                source.TryGetValue(path, out string? local); remote.TryGetValue(path, out string? target); string? baseline = null; checkpoint?.ContentHashes.TryGetValue(path, out baseline);
                bool localChanged = checkpoint == null ? !string.Equals(local, target, StringComparison.Ordinal) : !string.Equals(local, baseline, StringComparison.Ordinal);
                bool remoteChanged = checkpoint == null ? !string.Equals(target, local, StringComparison.Ordinal) : !string.Equals(target, baseline, StringComparison.Ordinal);
                if (!localChanged && !remoteChanged) continue;
                if (localChanged && remoteChanged && !string.Equals(local, target, StringComparison.Ordinal)) result.Add(new GoogleSlidesDiffItem(GoogleWorkspaceDiffKind.Conflict, path, "The OfficeIMO source and Google presentation changed this item differently."));
                else if (localChanged) result.Add(new GoogleSlidesDiffItem(GoogleWorkspaceDiffKind.SourceChange, path, "The OfficeIMO source changed this item."));
                else result.Add(new GoogleSlidesDiffItem(GoogleWorkspaceDiffKind.RemoteChange, path, "The Google presentation changed this item."));
            }
            return result;
        }
        private static void ValidateCheckpoint(GoogleSlidesSyncCheckpoint? checkpoint) {
            if (checkpoint != null && checkpoint.HashFormatVersion != CurrentHashFormatVersion) {
                throw new InvalidOperationException("The Google Slides checkpoint uses an unversioned or unsupported hash format. Reconcile the source with the remote presentation, then establish a new synchronized baseline with CreateCheckpoint; do not relabel the old hashes.");
            }
        }
        private static IReadOnlyDictionary<string, string> Hashes(PowerPointDocument presentation) {
            var result = new Dictionary<string, string>(StringComparer.Ordinal) { ["presentation/size"] = Hash(GoogleWorkspaceCheckpointFormat.Format($"{presentation.SlideSize.Width.ToPoints()}|{presentation.SlideSize.Height.ToPoints()}")) };
            for (int index = 0; index < presentation.Slides.Count; index++) {
                PowerPointSlide slide = presentation.Slides[index]; string root = GoogleWorkspaceCheckpointFormat.Format($"slide/{index + 1}");
                PowerPointSlideBackground background = slide.GetBackground(); result[root] = Hash(GoogleWorkspaceCheckpointFormat.Format($"{slide.Hidden}|{BackgroundFingerprint(background)}"));
                // Slides has no alternate content, so a slide with it is keyed by the place each shape has after the export.
                IReadOnlyList<PowerPointShape> shapes = slide.ShownTopLevelShapes;
                bool wrapped = shapes.Any(shape => shape.IsNestedOnSlide);
                for (int position = 0; position < shapes.Count; position++) {
                    PowerPointShape shape = shapes[position];
                    string key = GoogleWorkspaceCheckpointFormat.Format($"element/{(wrapped ? position : shape.DrawingOrder)}");
                    string text = shape is PowerPointTextBox box ? ProjectedText(box.Paragraphs, box.TextListStyleElement, box.TextMasterStyleElement)
                        : shape is PowerPointTable table ? string.Join("|", table.Rows.SelectMany((row, rowIndex) => row.Cells.Select((cell, columnIndex) =>
                            ProjectedText(cell.Paragraphs, cell.TextListStyleElement, cell.TextMasterStyleElement,
                                PowerPointSlideImageRenderer.ResolveTableCellTextStyleElements(table, rowIndex, columnIndex)))))
                        : string.Empty;
                    string geometry = shape switch {
                        PowerPointTextBox textBox when textBox.ShapeType.HasValue => textBox.ShapeType.Value.ToOpenXmlToken(),
                        PowerPointAutoShape autoShape when autoShape.ShapeType.HasValue => autoShape.ShapeType.Value.ToOpenXmlToken(),
                        _ => string.Empty,
                    };
                    string textStyle = TextStyleFingerprint(shape);
                    string picture = shape is PowerPointImage image
                        ? GoogleWorkspaceCheckpointFormat.Format($"{image.ContentType}|{Hash(image.ToBytes())}|{image.Crop.Left}|{image.Crop.Top}|{image.Crop.Right}|{image.Crop.Bottom}")
                        : string.Empty;
                    string shapeStyle = GoogleWorkspaceCheckpointFormat.Format($"{shape.FillColor}|{shape.FillOpacity}|{shape.StrokeColor}|{shape.StrokeWidth?.ToPoints()}");
                    result[GoogleWorkspaceCheckpointFormat.Format($"{root}/{key}")] = Hash(GoogleWorkspaceCheckpointFormat.Format($"{shape.ShapeContentType}|{shape.Name}|{shape.Left.ToPoints()}|{shape.Top.ToPoints()}|{shape.Width.ToPoints()}|{shape.Height.ToPoints()}|{shape.Rotation}|{shape.HorizontalFlip}|{shape.VerticalFlip}|{geometry}|{text}|{textStyle}|{picture}|{shapeStyle}"));
                }
                if (slide.Notes.TryGetExistingText(out string notes)) result[root + "/notes"] = Hash(notes);
            }
            return result;
        }
        private static string TextStyleFingerprint(PowerPointShape shape) {
            var result = new StringBuilder();
            if (shape is PowerPointTextBox textBox) {
                AppendParagraphFingerprint(result, textBox.Paragraphs, textBox.TextListStyleElement, textBox.TextMasterStyleElement);
            } else if (shape is PowerPointTable table) {
                AppendFingerprintValue(result, table.Rows.Count);
                for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
                    PowerPointTableRow row = table.Rows[rowIndex];
                    AppendFingerprintValue(result, row.Cells.Count);
                    for (int columnIndex = 0; columnIndex < row.Cells.Count; columnIndex++) {
                        PowerPointTableCell cell = row.Cells[columnIndex];
                        AppendParagraphFingerprint(result, cell.Paragraphs, cell.TextListStyleElement, cell.TextMasterStyleElement,
                            PowerPointSlideImageRenderer.ResolveTableCellTextStyleElements(table, rowIndex, columnIndex));
                    }
                }
            }
            return result.ToString();
        }
        private static string ProjectedText(
            IReadOnlyList<PowerPointParagraph> paragraphs,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle,
            IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) => string.Join(
                "\n", paragraphs.Select(paragraph => string.Concat(paragraph.ShownInlineNodes.Select(node =>
                    GoogleSlidesBatchCompiler.GetGoogleInlineText(node, paragraph, listStyle, masterTextStyle, tableTextStyles)))));
        private static void AppendParagraphFingerprint(
            StringBuilder result,
            IReadOnlyList<PowerPointParagraph> paragraphs,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle,
            IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) {
            AppendFingerprintValue(result, paragraphs.Count);
            foreach (PowerPointParagraph paragraph in paragraphs) {
                var inlines = new List<(PowerPointParagraphInline Node, string Text, string Style, bool Equation)>();
                foreach (PowerPointParagraphInline node in paragraph.ShownInlineNodes) {
                    string text = GoogleSlidesBatchCompiler.GetGoogleInlineText(node, paragraph, listStyle, masterTextStyle, tableTextStyles);
                    string style = RunStyleFingerprint(node, paragraph, listStyle, masterTextStyle, tableTextStyles);
                    // Google Slides joins the text of an equation with its neighbours of the same style.
                    if (inlines.Count > 0 && inlines[inlines.Count - 1] is var last && (last.Equation || node.IsEquation)
                        && node.Kind == PowerPointParagraphInlineKind.Run && last.Node.Kind == PowerPointParagraphInlineKind.Run && style == last.Style) {
                        inlines[inlines.Count - 1] = (last.Node, last.Text + text, style, true);
                    } else {
                        inlines.Add((node, text, style, node.IsEquation));
                    }
                }
                AppendFingerprintValue(result, inlines.Count);
                foreach ((PowerPointParagraphInline node, string text, string style, _) in inlines) {
                    AppendFingerprintValue(result, node.Kind);
                    AppendFingerprintValue(result, text);
                    AppendFingerprintValue(result, node.FieldId);
                    AppendFingerprintValue(result, node.FieldType);
                    result.Append(style);
                }
            }
        }
        private static string RunStyleFingerprint(PowerPointParagraphInline node, PowerPointParagraph paragraph,
            OfficeXmlNode listStyle, OfficeXmlNode masterTextStyle, IReadOnlyList<OfficeXmlNode>? tableTextStyles) {
            if (node.Run == null && !node.IsEquation) return string.Empty;
            var result = new StringBuilder();
            GoogleSlidesBatchCompiler.EffectiveGoogleRunStyle effective = node.Run == null
                ? GoogleSlidesBatchCompiler.ToGoogleRunStyle(PowerPointEffectiveRunStyleResolver.ResolveEquation(paragraph, listStyle, masterTextStyle, tableTextStyles))
                : GoogleSlidesBatchCompiler.ResolveEffectiveRunStyle(node.Run, paragraph, listStyle, masterTextStyle, tableTextStyles);
            AppendFingerprintValue(result, effective.Bold);
            AppendFingerprintValue(result, effective.Italic);
            AppendFingerprintValue(result, effective.Underline);
            AppendFingerprintValue(result, effective.Strikethrough);
            AppendFingerprintValue(result,
                effective.Capitalization == OfficeCapitalization.SmallCaps);
            AppendFingerprintValue(result,
                GoogleSlidesBatchCompiler.ToGoogleBaselineOffset(effective.BaselinePercent));
            AppendFingerprintValue(result, effective.FontSizePoints.HasValue
                ? (int?)Math.Round(effective.FontSizePoints.Value, MidpointRounding.AwayFromZero)
                : null);
            AppendFingerprintValue(result, effective.FontName);
            AppendFingerprintValue(result, GoogleSlidesBatchCompiler.NormalizeColorHex(effective.Color));
            AppendFingerprintValue(result, GoogleSlidesBatchCompiler.ToGoogleHyperlink(node.Run?.Hyperlink));
            return result.ToString();
        }
        private static void AppendFingerprintValue(StringBuilder target, object? value) {
            string text = GoogleWorkspaceCheckpointFormat.Format($"{value}");
            target.Append(text.Length.ToString(CultureInfo.InvariantCulture)).Append(':').Append(text).Append('|');
        }
        private static string BackgroundFingerprint(PowerPointSlideBackground background) => background.Kind switch {
            PowerPointSlideBackgroundKind.Image => GoogleWorkspaceCheckpointFormat.Format($"{background.Kind}|{Hash(background.ToBytes() ?? Array.Empty<byte>())}|{background.ImageContentType}|{background.ImageCrop.Left}|{background.ImageCrop.Top}|{background.ImageCrop.Right}|{background.ImageCrop.Bottom}"),
            PowerPointSlideBackgroundKind.LinearGradient => GoogleWorkspaceCheckpointFormat.Format($"{background.Kind}|{FingerprintColor(background.GradientStartColor)}|{FingerprintColor(background.GradientEndColor)}|{background.GradientAngleDegrees}"),
            PowerPointSlideBackgroundKind.Unsupported => $"{background.Kind}|{background.UnsupportedReason}",
            _ => $"{background.Kind}|{FingerprintColor(background.Color)}",
        };
        private static string? FingerprintColor(OfficeColor? color) =>
            color is { } value ? (value.A == 255 ? value.ToRgbHex() : value.ToHex()) : null;
        private static string Hash(string value) { using SHA256 sha = SHA256.Create(); return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(value ?? string.Empty))).Replace("-", string.Empty); }
        private static string Hash(byte[] value) { using SHA256 sha = SHA256.Create(); return BitConverter.ToString(sha.ComputeHash(value ?? Array.Empty<byte>())).Replace("-", string.Empty); }
    }
}
