using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint.LegacyPpt.Internal {
    /// <summary>
    /// The runs, fields, line breaks and paragraph marks that make up the text of a projected shape. Comparing it with the
    /// text as edited tells which characters changed, so their original records can be adjusted instead of written anew.
    /// </summary>
    internal sealed class LegacyPptTextLayout {
        private const int A = LegacyPptXml.A;
        private readonly IReadOnlyList<string> _segments;
        private readonly string _paragraphFormatting;
        private readonly string? _runFormatting;

        private LegacyPptTextLayout(IReadOnlyList<string> segments, string paragraphFormatting, string? runFormatting,
            bool isUniform) {
            _segments = segments;
            _paragraphFormatting = paragraphFormatting;
            _runFormatting = runFormatting;
            IsUniform = isUniform;
        }

        /// <summary>Gets whether every paragraph and run carries the formatting of the first one, and no run is a field.</summary>
        private bool IsUniform { get; }

        internal static LegacyPptTextLayout? Create(LegacyPptProjectedShape projected) {
            OfficeXmlNode shape = projected.Element;
            OfficeXmlNode body = shape.Is(LegacyPptXml.P, "sp") ? shape.Child(LegacyPptXml.P, "txBody") : default;
            if (body.IsNone) return null;
            var segments = new List<string>();
            string? firstParagraph = null;
            string? firstRun = null;
            bool uniform = true;
            foreach (OfficeXmlNode paragraph in body.Children(A, "p")) {
                string paragraphFormatting = Digest(paragraph.Child(A, "pPr")) + "\n" + Digest(paragraph.Child(A, "endParaRPr"))
                    + "\n" + LegacyPptShapeProjection.CreatePictureBulletImageFingerprint(paragraph, projected.Part);
                if (firstParagraph != null) segments.Add("\n");
                firstParagraph ??= paragraphFormatting;
                uniform &= string.Equals(paragraphFormatting, firstParagraph, StringComparison.Ordinal);
                foreach (OfficeXmlNode child in paragraph.Children()) {
                    if (child.Is(A, "r")) {
                        segments.Add(child.ChildText(A, "t") ?? string.Empty);
                    } else if (child.Is(A, "br")) {
                        segments.Add("\v");
                    } else if (child.Is(A, "fld")) {
                        segments.Add("*");
                        uniform = false;
                    } else {
                        continue;
                    }
                    string runFormatting = Digest(child.Child(A, "rPr"));
                    firstRun ??= runFormatting;
                    uniform &= string.Equals(runFormatting, firstRun, StringComparison.Ordinal);
                }
            }
            if (firstParagraph == null) return null;
            // The first character is the end of an empty paragraph when no run comes before it.
            string? text = segments.FirstOrDefault(segment => segment.Length > 0);
            bool startsWithRun = text != null && text != "\n" && segments[0].Length > 0;
            return new LegacyPptTextLayout(segments, Digest(body.Child(A, "lstStyle")) + "\n" + firstParagraph, startsWithRun ? firstRun : null, uniform);
        }

        /// <summary>
        /// Describes how this text became <paramref name="current"/>, or returns null when its formatting changed as well.
        /// </summary>
        internal LegacyPptTextReplacement? CompareWith(LegacyPptTextLayout current, bool sameFormatting) {
            if (sameFormatting && _segments.Count == current._segments.Count) {
                bool sameStructure = true;
                for (int index = 0; index < _segments.Count && sameStructure; index++) {
                    string left = _segments[index];
                    string right = current._segments[index];
                    sameStructure = string.Equals(left, right, StringComparison.Ordinal)
                        || !HasBreak(left) && !HasBreak(right);
                }
                if (sameStructure) return new LegacyPptTextReplacement(_segments, current._segments);
            }
            if (!current.IsUniform || current._segments.Count > 0 && current._segments[0] == "\n"
                || !string.Equals(_paragraphFormatting, current._paragraphFormatting, StringComparison.Ordinal)) return null;
            string runFormatting = current._runFormatting ?? string.Empty;
            // Text typed into an empty first paragraph has no formatting of its own.
            bool clearsCharacterFormatting = _runFormatting == null && runFormatting.Length == 0;
            return clearsCharacterFormatting || string.Equals(_runFormatting, runFormatting, StringComparison.Ordinal)
                ? new LegacyPptTextReplacement(new[] { string.Concat(_segments) },
                    new[] { string.Concat(current._segments) }, replacesAll: true, clearsCharacterFormatting)
                : null;
        }

        private static bool HasBreak(string text) => text.IndexOfAny(new[] { '\r', '\n', '\v' }) >= 0;

        private static string Digest(OfficeXmlNode properties) {
            if (properties.IsNone) return string.Empty;
            OfficeXmlNode clone = properties.Clone();
            clone.RemoveChildren(A, "hlinkClick");
            clone.RemoveChildren(A, "hlinkMouseOver");
            return !LegacyPptShapeProjection.HasAttributes(clone) && clone.FirstChild.IsNone
                ? string.Empty
                : LegacyPptXml.Digest(clone);
        }
    }

    /// <summary>A text change that keeps the formatting, with the new position of every original character boundary.</summary>
    internal sealed class LegacyPptTextReplacement {
        private readonly IReadOnlyList<string> _original;
        private readonly IReadOnlyList<string> _current;

        internal LegacyPptTextReplacement(IReadOnlyList<string> original, IReadOnlyList<string> current,
            bool replacesAll = false, bool clearsCharacterFormatting = false) {
            _original = original;
            _current = current;
            OriginalText = string.Concat(original);
            CurrentText = string.Concat(current);
            ReplacesAll = replacesAll;
            ClearsCharacterFormatting = clearsCharacterFormatting;
        }

        internal string OriginalText { get; }

        internal string CurrentText { get; }

        /// <summary>Gets whether the whole text was replaced and takes the formatting of the original's first character.</summary>
        internal bool ReplacesAll { get; }

        /// <summary>Gets whether the new text has only the formatting it inherits.</summary>
        internal bool ClearsCharacterFormatting { get; }

        /// <summary>Gets where a boundary of the original text, up to the one behind its terminator, lies now.</summary>
        internal int Map(int offset) {
            if (offset <= 0) return 0;
            if (offset > OriginalText.Length) return checked(CurrentText.Length + offset - OriginalText.Length);
            if (ReplacesAll) return CurrentText.Length + 1;
            int originalStart = 0;
            int currentStart = 0;
            for (int index = 0; index < _original.Count; index++) {
                int length = _original[index].Length;
                // Text typed into an empty paragraph belongs to that paragraph, whose mark comes next.
                if (offset < originalStart + length || length == 0 && offset == originalStart) {
                    return currentStart + Math.Min(offset - originalStart, _current[index].Length);
                }
                originalStart += length;
                currentStart += _current[index].Length;
            }
            return CurrentText.Length;
        }

        /// <summary>Gets whether a range of the original text holds characters that were replaced.</summary>
        internal bool Touches(int start, int end) {
            if (ReplacesAll) return true;
            int position = 0;
            for (int index = 0; index < _original.Count; index++) {
                int segmentEnd = position + _original[index].Length;
                if (position < end && (segmentEnd > start || segmentEnd == position && position == start)
                    && !string.Equals(_original[index], _current[index], StringComparison.Ordinal)) return true;
                position = segmentEnd;
            }
            return false;
        }
    }
}
