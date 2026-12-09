namespace OfficeIMO.Excel {
    public sealed partial class ExcelImage {
        /// <summary>
        /// Removes the picture and its anchor from the worksheet. Its media is deleted only when no other picture in
        /// the worksheet drawing still shows it; a drawing left empty is removed from the worksheet.
        /// This handle cannot be used afterwards.
        /// </summary>
        public override void Remove() => _drawingHandle.Sheet.RemoveDrawingContent(() => (PictureNode, DrawingsPartRef));

        /// <summary>
        /// Replaces the picture's image in place. The anchor, size, crop, rotation, transparency, alternative text and
        /// hyperlink stay as they are. An SVG gets a PNG fallback as <see cref="ExcelSheet.AddImage(int, int, byte[], ExcelImageOptions?)"/> writes it.
        /// Media the picture no longer uses is deleted unless another picture shares it.
        /// </summary>
        /// <param name="imageBytes">The new image bytes.</param>
        /// <param name="contentType">The MIME type, such as <c>image/jpeg</c>; null detects it from the bytes.</param>
        /// <returns>The same picture.</returns>
        public ExcelImage ReplaceImage(byte[] imageBytes, string? contentType = null) {
            (byte[] bytes, string resolvedType) = ExcelSheet.PrepareReplacementImage(imageBytes, contentType, null, nameof(imageBytes));
            return ReplaceImageCore(bytes, resolvedType);
        }

        /// <summary>Replaces the picture's image in place with an image read from a stream, which stays open. See <see cref="ReplaceImage(byte[], string?)"/>.</summary>
        /// <param name="stream">The stream to read the new image from.</param>
        /// <returns>The same picture.</returns>
        public ExcelImage ReplaceImage(Stream stream) {
            (byte[] bytes, string contentType) = ExcelSheet.LoadReplacementImage(stream);
            return ReplaceImageCore(bytes, contentType);
        }

        /// <summary>Replaces the picture's image in place with an image file. See <see cref="ReplaceImage(byte[], string?)"/>.</summary>
        /// <param name="path">The image file path.</param>
        /// <returns>The same picture.</returns>
        public ExcelImage ReplaceImage(string path) {
            (byte[] bytes, string contentType) = ExcelSheet.LoadReplacementImage(path);
            return ReplaceImageCore(bytes, contentType);
        }

        private ExcelImage ReplaceImageCore(byte[] bytes, string contentType) {
            _drawingHandle.Sheet.ReplacePictureImage(() => (PictureNode, DrawingsPartRef), bytes, contentType);
            return this;
        }
    }
}
