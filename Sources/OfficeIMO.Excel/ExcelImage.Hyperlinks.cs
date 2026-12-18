using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class ExcelImage {
        /// <summary>
        /// Gets or sets the picture's external hyperlink target. Null removes the click link.
        /// Targets are stored in the workbook and are never opened by OfficeIMO.
        /// </summary>
        /// <remarks>
        /// Image handles remain usable after saving while the picture belongs to the workbook.
        /// Removing the picture or its worksheet invalidates its handles.
        /// Reading is supported on read-only workbooks; changing the link requires a writable workbook.
        /// Fluent chains and image scopes set the link through <c>Hyperlink(target, toolTip)</c>.
        /// </remarks>
        [PowerForge.Fluent.NoFluent]
        public Uri? Hyperlink {
            get => Locking.ExecuteRead(_document.EnsureLock(), () => {
                RequireCurrentHyperlinkOwner();
                string? id = DrawingProperties.Child(A, "hlinkClick").RelationshipAttribute("id");
                return string.IsNullOrEmpty(id)
                    ? null
                    : DrawingsPartRef.GetHyperlinkUri(id!, externalOnly: true);
            });
            set => SetHyperlinkCore(value, null, replaceToolTip: false);
        }

        /// <summary>
        /// Sets the picture's external click target together with the tooltip shown for it, replacing any existing
        /// link and tooltip. Use <see cref="Hyperlink"/> to change only the target or to remove the link.
        /// </summary>
        /// <param name="target">The external hyperlink target. It is stored in the workbook and never opened by OfficeIMO.</param>
        /// <param name="toolTip">The tooltip text, or <see langword="null"/> for no tooltip.</param>
        /// <returns>The same picture.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelImage SetHyperlink(Uri target, string? toolTip = null) {
            ArgumentNullException.ThrowIfNull(target);
            SetHyperlinkCore(target, toolTip, replaceToolTip: true);
            return this;
        }

        private void SetHyperlinkCore(Uri? value, string? toolTip, bool replaceToolTip) =>
            Locking.ExecuteWrite(_document.EnsureLock(), () => {
                RequireCurrentHyperlinkOwner();
                if (ExcelPartRef.IsReadOnlyPackage(_document)) {
                    throw new InvalidOperationException("Picture hyperlinks cannot be changed in a read-only workbook.");
                }
                OfficeXmlNode properties = DrawingProperties;
                if (properties.IsNone) throw new InvalidOperationException("The picture is missing its drawing properties.");
                OfficeXmlNode link = properties.Child(A, "hlinkClick");
                string? previousId = link.RelationshipAttribute("id");
                if (value == null) {
                    if (link.Exists) link.Remove();
                } else {
                    string relationshipId = DrawingsPartRef.GetOrAddExternalHyperlinkWithSameText(value);
                    if (link.IsNone) {
                        link = properties.AddOrdered(properties.New(A, "hlinkClick"), ExcelDrawingXml.NonVisualDrawingPropertiesOrder);
                    }
                    link.SetAttribute(R, "id", relationshipId);
                    link.SetAttribute("action", null);
                    if (replaceToolTip) link.SetAttribute("tooltip", toolTip);
                }
                RemoveUnusedPictureHyperlink(previousId);
                Save();
            });

        private void RequireCurrentHyperlinkOwner() {
            ExcelPartRef drawingsPart = DrawingsPartRef;
            if (!ExcelPartRef.WorksheetParts(_document).Any(part => part.Drawings == drawingsPart)
                || PictureNode.Ancestor(Xdr, "wsDr") != drawingsPart.Root) {
                throw new InvalidOperationException(
                    "The picture is no longer part of the current workbook package. Obtain a current image from ExcelDocument.Sheets before reading or changing its hyperlink.");
            }
        }

        private void RemoveUnusedPictureHyperlink(string? id) {
            if (string.IsNullOrEmpty(id)) return;
            ExcelPartRef drawingsPart = DrawingsPartRef;
            if (!drawingsPart.HasHyperlink(id!)) return;
            bool referenced = ExcelDrawingXml.HasRelationshipAttribute(drawingsPart.Root, "id", id!);
            if (!referenced) drawingsPart.RemoveHyperlink(id!);
        }
    }
}
