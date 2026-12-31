namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>
    /// Renames the scoped faces of an owned drawing and the families its plain text requests, including nested and mask
    /// content. Only names change, so glyphs already prepared for a face stay valid.
    /// </summary>
    internal void RenameFonts(Func<string, string> renameFace, Func<string, string> renameRequest, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (HasScopedFonts) Fonts.RenameFamilies(renameFace);
        for (int index = 0; index < _elements.Count; index++) {
            OfficeDrawingElement element = _elements[index];
            if (element is OfficeDrawingText text) {
                string family = renameRequest(text.Font.FamilyName);
                if (string.Equals(family, text.Font.FamilyName, StringComparison.Ordinal)) continue;
                OfficeDrawingText renamed = text.CloneWithFont(text.Font.WithFamilyName(family));
                renamed.PreparedShaping = text.PreparedShaping;
                renamed.SourceElementIds = text.SourceElementIds;
                renamed.SourcePaintOrder = text.SourcePaintOrder;
                ReplaceElement(index, text, renamed);
            } else if (element is OfficeDrawingGroup group) {
                group.InnerDrawing.RenameFonts(renameFace, renameRequest, cancellationToken);
            } else if (element is OfficeDrawingEffectGroup effect) {
                effect.InnerDrawing.RenameFonts(renameFace, renameRequest, cancellationToken);
                effect.SoftMask?.InnerDrawing.RenameFonts(renameFace, renameRequest, cancellationToken);
            } else if (element is OfficeDrawingTilingPattern pattern) {
                pattern.DetachTile().RenameFonts(renameFace, renameRequest, cancellationToken);
            }
        }
    }
}
