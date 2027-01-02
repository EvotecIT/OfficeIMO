namespace OfficeIMO.PowerPoint {
    /// <summary>What happened to a slide, a shape or the notes between two versions of a presentation.</summary>
    public enum PowerPointComparisonChangeKind {
        /// <summary>Only the newer version has it.</summary>
        Inserted,
        /// <summary>Only the older version has it.</summary>
        Deleted,
        /// <summary>Both versions have it, with different content.</summary>
        Modified,
        /// <summary>The slide is the same, at another place in the presentation.</summary>
        Moved
    }

    /// <summary>The part of a presentation a comparison finding is about.</summary>
    public enum PowerPointComparisonScope {
        /// <summary>A whole slide, or what belongs to none of its shapes, such as its layout, background or transition.</summary>
        Slide,
        /// <summary>A shape, picture, table, chart or group on a slide.</summary>
        Shape,
        /// <summary>The speaker notes of a slide.</summary>
        Notes
    }

    /// <summary>One difference between two versions of a presentation.</summary>
    public sealed class PowerPointComparisonFinding {
        internal PowerPointComparisonFinding(PowerPointComparisonScope scope, PowerPointComparisonChangeKind changeKind, int? sourceSlide, int? targetSlide,
            string? shapeName, string? sourceText, string? targetText, string message) {
            Scope = scope;
            ChangeKind = changeKind;
            SourceSlide = sourceSlide;
            TargetSlide = targetSlide;
            ShapeName = shapeName;
            SourceText = sourceText;
            TargetText = targetText;
            Message = message;
        }

        /// <summary>What the finding is about.</summary>
        public PowerPointComparisonScope Scope { get; }
        /// <summary>What happened to it.</summary>
        public PowerPointComparisonChangeKind ChangeKind { get; }
        /// <summary>The number of the slide in the older version, counted from one, or null when the slide is new.</summary>
        public int? SourceSlide { get; }
        /// <summary>The number of the slide in the newer version, counted from one, or null when the slide was removed.</summary>
        public int? TargetSlide { get; }
        /// <summary>The name of the shape, or null when the finding is not about a shape.</summary>
        public string? ShapeName { get; }
        /// <summary>The text in the older version, or null when there is none.</summary>
        public string? SourceText { get; }
        /// <summary>The text in the newer version, or null when there is none.</summary>
        public string? TargetText { get; }
        /// <summary>The finding as a sentence.</summary>
        public string Message { get; }
    }

    /// <summary>The differences between two versions of a presentation.</summary>
    public sealed class PowerPointComparisonResult {
        internal PowerPointComparisonResult(IReadOnlyList<PowerPointComparisonFinding> findings) => Findings = findings;

        /// <summary>Every difference, in the slide order of the newer version, with removed slides last.</summary>
        public IReadOnlyList<PowerPointComparisonFinding> Findings { get; }
        /// <summary>Whether the versions differ.</summary>
        public bool HasChanges => Findings.Count > 0;
    }
}
