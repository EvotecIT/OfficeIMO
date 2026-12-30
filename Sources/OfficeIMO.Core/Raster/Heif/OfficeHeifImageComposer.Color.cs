namespace OfficeIMO.Drawing;

internal sealed partial class OfficeHeifImageComposer {
    /// <returns>What to report when the colors are only approximated, otherwise null.</returns>
    private string? ApplyColor(OfficeRasterImage image, OfficeHeifItemInfo item, out byte[]? keptProfile) {
        keptProfile = null;
        var properties = item.PropertyAssociations.Where(p => p.PropertyType == "colr").ToArray();
        if (properties.Length == 0 && item.ItemType is "grid" or "iden") {
            uint[] children = Targets(item.ItemId, "dimg");
            if (children.Length > 0) return ApplyColor(image, FindItem(children[0]), out keptProfile);
        }
        OfficeHeifItemPropertyAssociationInfo? icc = null, nclx = null;
        foreach (var property in properties) {
            Require(property.PayloadLength >= 4, "Truncated HEIF color property.");
            int p = property.PayloadOffset;
            string kind = System.Text.Encoding.ASCII.GetString(_bytes, p, 4);
            if (kind is "prof" or "rICC") {
                Require(icc == null, "Ambiguous HEIF ICC profiles.");
                icc = property;
            } else if (kind == "nclx") {
                Require(nclx == null && property.PayloadLength == 11, "Invalid HEIF nclx property.");
                nclx = property;
            } else if (property.IsEssential) throw new NotSupportedException("Unsupported HEIF color property: " + kind + ".");
        }
        string? note = null;
        if (icc != null) {
            int length = icc.PayloadLength - 4;
            byte[]? profile = null;
            if (length is > 0 and <= OfficeIccPixelConverter.MaximumProfileBytes) {
                profile = new byte[length];
                Buffer.BlockCopy(_bytes, icc.PayloadOffset + 4, profile, 0, length);
            }
            if (_options.KeepSourceColors && OfficeIccPixelConverter.CanApply(image, profile, _retained, _options.CancellationToken)) keptProfile = profile;
            else note = OfficeIccPixelConverter.Apply(image, null, profile, _retained, _options.CancellationToken);
        }
        // A profile that cannot be applied leaves the choice to the code points.
        if (nclx != null && (icc == null || note != null)) {
            int p = nclx.PayloadOffset + 4;
            if (OfficeAvifColorConverter.ConvertRgbToSrgb(image, (ushort)U16(_bytes, p), (ushort)U16(_bytes, p + 2), _options.CancellationToken))
                return OfficeRasterDecodeInfo.HdrToneMappedMessage;
        }
        return note;
    }
}
