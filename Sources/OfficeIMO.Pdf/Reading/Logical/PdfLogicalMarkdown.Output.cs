namespace OfficeIMO.Pdf;

public static partial class PdfLogicalMarkdownExtensions {
    /// <summary>
    /// Collects the blocks of the document and writes them once. Pictures are encoded straight into the finished text,
    /// because their data is often far larger than everything else.
    /// </summary>
    private sealed class MarkdownOutput {
        private readonly List<(string Text, byte[]? Image)> _parts = new();
        private long _length;

        internal long Length => _length;

        /// <summary>Adds a block without the white space around it, so the output never ends with white space.</summary>
        internal void AppendBlock(string markdown, bool tight = false, bool preserveIndent = false, byte[]? embeddedImage = null) {
            if (string.IsNullOrWhiteSpace(markdown)) {
                return;
            }

            if (_parts.Count > 0) {
                Add(Environment.NewLine);
                if (!tight) Add(Environment.NewLine);
            }

            Add(preserveIndent ? markdown.TrimEnd() : markdown.Trim(), embeddedImage);
            if (embeddedImage != null) Add(")");
        }

        private void Add(string text, byte[]? image = null) {
            _parts.Add((text, image));
            _length += text.Length;
            if (image != null) _length += (image.LongLength + 2L) / 3L * 4L;
        }

        public override string ToString() {
            if (_length > int.MaxValue) throw new InvalidOperationException("The Markdown is larger than one string can hold.");
#if NET6_0_OR_GREATER
            return string.Create((int)_length, _parts, static (target, parts) => {
                foreach ((string text, byte[]? image) in parts) {
                    text.AsSpan().CopyTo(target);
                    target = target.Slice(text.Length);
                    if (image == null) continue;
                    Convert.TryToBase64Chars(image, target, out int written);
                    target = target.Slice(written);
                }
            });
#else
            var target = new char[_length];
            int position = 0;
            foreach ((string text, byte[]? image) in _parts) {
                text.CopyTo(0, target, position, text.Length);
                position += text.Length;
                if (image != null) position += Convert.ToBase64CharArray(image, 0, image.Length, target, position);
            }
            return new string(target);
#endif
        }
    }
}
