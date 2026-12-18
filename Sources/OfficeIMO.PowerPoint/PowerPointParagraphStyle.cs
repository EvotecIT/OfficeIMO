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
            global::OfficeIMO.OfficeLength? firstLineIndent = null,
            global::OfficeIMO.OfficeLength? indentStart = null,
            global::OfficeIMO.OfficeLength? hangingIndent = null,
            OfficeLineSpacing? lineSpacing = null,
            global::OfficeIMO.OfficeLength? spacingBefore = null,
            global::OfficeIMO.OfficeLength? spacingAfter = null) {
            Alignment = alignment;
            Level = level;
            FirstLineIndent = firstLineIndent;
            IndentStart = indentStart;
            HangingIndent = hangingIndent;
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
        /// First-line indent relative to <see cref="IndentStart"/>; a negative value hangs the first line.
        /// </summary>
        public global::OfficeIMO.OfficeLength? FirstLineIndent { get; }

        /// <summary>
        /// Indent from the leading edge of the text box.
        /// </summary>
        public global::OfficeIMO.OfficeLength? IndentStart { get; }

        /// <summary>
        /// Hanging indent: sets <see cref="IndentStart"/> to this value and hangs the first line by the same amount.
        /// </summary>
        public global::OfficeIMO.OfficeLength? HangingIndent { get; }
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
            if (HangingIndent != null) {
                paragraph.SetHangingIndent(HangingIndent.Value);
            } else {
                if (IndentStart != null) {
                    paragraph.IndentStart = IndentStart;
                }
                if (FirstLineIndent != null) {
                    paragraph.FirstLineIndent = FirstLineIndent;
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
            return new PowerPointParagraphStyle(alignment, Level, FirstLineIndent, IndentStart, HangingIndent,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new list level.
        /// </summary>
        public PowerPointParagraphStyle WithLevel(int level) {
            return new PowerPointParagraphStyle(Alignment, level, FirstLineIndent, IndentStart, HangingIndent,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new first-line indent.
        /// </summary>
        public PowerPointParagraphStyle WithFirstLineIndent(global::OfficeIMO.OfficeLength? firstLineIndent) {
            return new PowerPointParagraphStyle(Alignment, Level, firstLineIndent, IndentStart, HangingIndent,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new start indent.
        /// </summary>
        public PowerPointParagraphStyle WithIndentStart(global::OfficeIMO.OfficeLength? indentStart) {
            return new PowerPointParagraphStyle(Alignment, Level, FirstLineIndent, indentStart, HangingIndent,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new hanging indent.
        /// </summary>
        public PowerPointParagraphStyle WithHangingIndent(global::OfficeIMO.OfficeLength? hangingIndent) {
            return new PowerPointParagraphStyle(Alignment, Level, FirstLineIndent, IndentStart, hangingIndent,
                LineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new line spacing physical length.
        /// </summary>
        public PowerPointParagraphStyle WithLineSpacing(OfficeLineSpacing? lineSpacing) {
            return new PowerPointParagraphStyle(Alignment, Level, FirstLineIndent, IndentStart, HangingIndent,
                lineSpacing, SpacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new space before physical length.
        /// </summary>
        public PowerPointParagraphStyle WithSpacingBefore(global::OfficeIMO.OfficeLength? spacingBefore) {
            return new PowerPointParagraphStyle(Alignment, Level, FirstLineIndent, IndentStart, HangingIndent,
                LineSpacing, spacingBefore, SpacingAfter);
        }

        /// <summary>
        /// Returns a copy with a new space after physical length.
        /// </summary>
        public PowerPointParagraphStyle WithSpacingAfter(global::OfficeIMO.OfficeLength? spacingAfter) {
            return new PowerPointParagraphStyle(Alignment, Level, FirstLineIndent, IndentStart, HangingIndent,
                LineSpacing, SpacingBefore, spacingAfter);
        }
    }
}
