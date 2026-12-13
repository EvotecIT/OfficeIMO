using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    public sealed partial class AccessDesigner {
        /// <summary>Replaces an opaque ACE 12 embedded bitmap without changing the control or its bounds.</summary>
        /// <remarks>The replacement must have the same pixel dimensions. Shared catalog entries are unaffected.</remarks>
        public void ReplaceEmbeddedImage(string controlName, OfficeRasterImage image, CancellationToken cancellationToken = default) {
            AccessDesign.ValidateName(controlName);
            if (image == null) throw new ArgumentNullException(nameof(image));
            if (Document.Profile != AccessFormatProfile.Ace12)
                throw new NotSupportedException("Embedded image editing requires ACE 12.");
            Document.EditGeometry(this, "designer.image", (bytes, _, limit) => {
                var root = AccessNativeDesigner.Read(bytes, limit, cancellationToken);
                if (root == null || root.ExtendedCompact || root.IncludesDelta)
                    throw new NotSupportedException("Expected an expanded designer without pending changes.");
                var matches = root.DescendantsAndSelf().Where(c =>
                    string.Equals(c.Name, controlName, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
                if (matches.Length != 1)
                    throw new ArgumentException("Choose a unique image control.", nameof(controlName));
                var control = matches[0];
                var property = AccessDesignReader.RequireBitmap(control);
                if (control.Width != image.Width * (long)AccessDesign.ImageTwipsPerPixel ||
                    control.Height != image.Height * (long)AccessDesign.ImageTwipsPerPixel)
                    throw new ArgumentException("Supply an image with the original pixel dimensions.", nameof(image));
                var replacement = AccessDesign.EncodeBitmap(image);
                var result = (byte[])bytes.Clone();
                // Preserve the original BITMAPINFOHEADER, optional trailer and every surrounding designer record.
                Buffer.BlockCopy(replacement, 40, result, property.PayloadOffset + 40, replacement.Length - 40);
                return result;
            }, cancellationToken);
        }
    }
}
