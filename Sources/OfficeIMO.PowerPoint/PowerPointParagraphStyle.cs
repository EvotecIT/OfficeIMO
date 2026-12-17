namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Defines paragraph formatting that can be applied to text boxes.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public readonly struct PowerPointParagraphStyle {
        /// <summary>
        /// Creates a new paragraph style instance.
        /// </summary>
        public PowerPointParagraphStyle(
            OfficeAlignment? alignment = null,
            int? level = null,
            global::OfficeIMO.OfficeLength? indent = null,
            global::OfficeIMO.OfficeLength? leftMargin = null,
            global::OfficeIMO.OfficeLength? hanging = null,
            OfficeLineSpacing? lineSpacing = null,
            global::OfficeIMO.OfficeLength? spacingBefore = null,
            global::OfficeIMO.OfficeLength? spacingAfter = null) {
            Alignment = alignment;
            Level = level;
            Indent = indent;
            LeftMargin = leftMargin;
            Hanging = hanging;
            LineSpacing = lineSpacing;
            SpacingBefore = spacingBefore;
            SpacingAfter = spacingAfter;
        }

        /// <summary>
        /// Paragraph alignment.
        /// </summary>
        public OfficeAlignment? Alignment { get; }

        /// <summary>
        /// Bullet/list level (0-8).
        /// </summary>
        public int? Level { get; }

        /// <summary>
        /// Indentation as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? Indent { get; }

        /// <summary>
        /// Left margin as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? LeftMargin { get; }

        /// <summary>
        /// Hanging indent as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? Hanging { get; }
        /// <summary>Line spacing: a multiple of the line height or an exact height.</summary>
        public OfficeLineSpacing? LineSpacing { get; }

        /// <summary>
        /// Space before the paragraph as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? SpacingBefore { get; }

        /// <summary>
        /// Space after the paragraph as a physical length.
        /// </summary>
        public global::OfficeIMO.OfficeLength? SpacingAfter { get; }

        /// <summary>
        /// A compact paragraph preset.
        /// </summary>
        public static PowerPointParagraphStyle Compact => new(lineSpacing: OfficeLineSpacing.Multiple(1.0), spacingAfter: global::OfficeIMO.OfficeLength.Points(0));

        /// <summary>
        /// A comfortable paragraph preset.
        /// </summary>
        public static PowerPointParagraphStyle Comfortable => new(lineSpacing: OfficeLineSpacing.Multiple(1.15), spacingAfter: global::OfficeIMO.OfficeLength.Points(2));

        /// <summary>
        /// A spacious paragraph preset.
        /// </summary>
        public static PowerPointParagraphStyle Spacious => new(lineSpacing: OfficeLineSpacing.Multiple(1.3), spacingAfter: global::OfficeIMO.OfficeLength.Points(4));

        /// <summary>
        /// Applies the style to a paragraph.
        /// </summary>
        public void Apply(PowerPointParagraph paragraph) {
            ArgumentNullException.ThrowIfNull(paragraph);

            if (Alignment != null) {
                paragraph.Alignment = Alignment;
            }
            if (Level != null) {
                paragraph.Level = Level;
            }
            if (Hanging != null) {
                paragraph.SetHanging(Hanging.Value);
            } else {
                if (LeftMargin != null) {
                    paragraph.LeftMargin = LeftMargin;
                }
                if (Indent != null) {
                    paragraph.Indent = Indent;
                }
            }

            if (LineSpacing != null) {
                paragraph.LineSpacing = LineSpacing;
            }

            if (SpacingBefore != null) {
                paragraph.SpacingBefore = SpacingBefore;
            }
            if (SpacingAfter != null) {
                paragraph.SpacingAfter = SpacingAfter;
            }
        }

        /// <summary>
        /// Returns a copy with a new alignment.
        /// </summary>
        public PowerPointParagraphStyle WithAlignment(OfficeAlignment alignment) {
            return new PowerPointParagraphStyle(alignment, Level, Indent, LeftMargin, Hanging,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new list level.
        /// </summary>
        public PowerPointParagraphStyle WithLevel(int level) {
            return new PowerPointParagraphStyle(Alignment, level, Indent, LeftMargin, Hanging,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new indentation physical length.
        /// </summary>
        public PowerPointParagraphStyle WithIndent(global::OfficeIMO.OfficeLength? indent) {
            return new PowerPointParagraphStyle(Alignment, Level, indent, LeftMargin, Hanging,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new left margin physical length.
        /// </summary>
        public PowerPointParagraphStyle WithLeftMargin(global::OfficeIMO.OfficeLength? leftMargin) {
            return new PowerPointParagraphStyle(Alignment, Level, Indent, leftMargin, Hanging,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new hanging indent physical length.
        /// </summary>
        public PowerPointParagraphStyle WithHanging(global::OfficeIMO.OfficeLength? hanging) {
            return new PowerPointParagraphStyle(Alignment, Level, Indent, LeftMargin, hanging,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new line spacing physical length.
        /// </summary>
        public PowerPointParagraphStyle WithLineSpacing(OfficeLineSpacing? lineSpacing) {
            return new PowerPointParagraphStyle(Alignment, Level, Indent, LeftMargin, Hanging,
                lineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new space before physical length.
        /// </summary>
        public PowerPointParagraphStyle WithSpacingBefore(global::OfficeIMO.OfficeLength? spacingBefore) {
            return new PowerPointParagraphStyle(Alignment, Level, Indent, LeftMargin, Hanging,
                LineSpacing, spacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new space after physical length.
        /// </summary>
        public PowerPointParagraphStyle WithSpacingAfter(global::OfficeIMO.OfficeLength? spacingAfter) {
            return new PowerPointParagraphStyle(Alignment, Level, Indent, LeftMargin, Hanging,
                LineSpacing, SpacingBefore, spacingAfter);
        }
    }
}
