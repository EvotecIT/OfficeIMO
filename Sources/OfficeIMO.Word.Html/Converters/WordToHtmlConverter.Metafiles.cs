namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// Reports whether a picture is declared as an EMF or WMF metafile, which browsers cannot display.
        /// The converter still checks the bytes before drawing it as SVG.
        /// </summary>
        private static bool IsMetafileImage(WordImage image) {
            string contentType = image.ContentType ?? string.Empty;
            if (contentType.IndexOf("emf", StringComparison.OrdinalIgnoreCase) >= 0
                || contentType.IndexOf("wmf", StringComparison.OrdinalIgnoreCase) >= 0) {
                return true;
            }

            string extension = System.IO.Path.GetExtension(image.FileName ?? string.Empty);
            return extension.Equals(".emf", StringComparison.OrdinalIgnoreCase)
                || extension.Equals(".wmf", StringComparison.OrdinalIgnoreCase);
        }
    }
}
