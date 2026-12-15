namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>Distributes shapes with a fixed spacing within a region.</summary>
        /// <param name="shapes">Shapes to arrange; null entries are ignored.</param>
        /// <param name="distribution">Axis along which shapes are distributed.</param>
        /// <param name="bounds">Region to distribute within. Null uses the bounds of the shapes themselves; use <see cref="GetContentBox"/> for the slide.</param>
        /// <param name="options">Spacing, alignment and scaling settings, or null for the defaults.</param>
        /// <remarks>Geometry uses whole native EMUs. OfficeLength factories specify the input unit.</remarks>
        public void DistributeShapesWithSpacing(IEnumerable<PowerPointShape> shapes, PowerPointShapeDistribution distribution,
            OfficeRect? bounds = null, PowerPointShapeSpacingOptions? options = null) {
            ArgumentNullException.ThrowIfNull(shapes);
            PowerPointShapeSpacingOptions resolvedOptions = options ?? new PowerPointShapeSpacingOptions();
            PowerPointShapeAlignment alignment = resolvedOptions.Alignment ?? GetDefaultSpacingAlignment(distribution);
            DistributeShapesWithSpacingInternal(shapes, distribution, bounds ?? GetSelectionBounds(shapes), resolvedOptions.Spacing.ToEmus(), alignment,
                resolvedOptions.CrossAxisAlignment, resolvedOptions.ClampSpacingToBounds,
                resolvedOptions.ScaleToFitBounds, resolvedOptions.PreserveAspect);
        }

        private static void DistributeHorizontalWithSpacingAligned(IReadOnlyList<PowerPointShape> shapes, OfficeRect bounds,
            long spacingEmus, PowerPointShapeAlignment alignment) {
            List<PowerPointShape> ordered = shapes.OrderBy(s => s.Left.ToEmus()).ToList();
            long totalWidth = ordered.Sum(s => s.Width.ToEmus());
            long totalSpacing = spacingEmus * (ordered.Count - 1);
            double blockWidth = totalWidth + totalSpacing;

            double start = bounds.Left.ToEmus();
            if (blockWidth <= bounds.Width.ToEmus()) {
                start = alignment switch {
                    PowerPointShapeAlignment.Left => bounds.Left.ToEmus(),
                    PowerPointShapeAlignment.Center => bounds.Left.ToEmus() + (bounds.Width.ToEmus() - blockWidth) / 2d,
                    PowerPointShapeAlignment.Right => bounds.Right.ToEmus() - blockWidth,
                    _ => throw new ArgumentOutOfRangeException(nameof(alignment))
                };
            }

            double current = start;
            foreach (PowerPointShape shape in ordered) {
                shape.Left= OfficeIMO.OfficeLength.Emus((long)Math.Round(current));
                current += shape.Width.ToEmus() + spacingEmus;
            }
        }

        private static void DistributeHorizontalWithSpacingAligned(IReadOnlyList<PowerPointShape> shapes, OfficeRect bounds,
            long spacingEmus, PowerPointShapeAlignment alignment, PowerPointShapeAlignment crossAxisAlignment) {
            List<PowerPointShape> ordered = shapes.OrderBy(s => s.Left.ToEmus()).ToList();
            long totalWidth = ordered.Sum(s => s.Width.ToEmus());
            long totalSpacing = spacingEmus * (ordered.Count - 1);
            double blockWidth = totalWidth + totalSpacing;

            double start = bounds.Left.ToEmus();
            if (blockWidth <= bounds.Width.ToEmus()) {
                start = alignment switch {
                    PowerPointShapeAlignment.Left => bounds.Left.ToEmus(),
                    PowerPointShapeAlignment.Center => bounds.Left.ToEmus() + (bounds.Width.ToEmus() - blockWidth) / 2d,
                    PowerPointShapeAlignment.Right => bounds.Right.ToEmus() - blockWidth,
                    _ => throw new ArgumentOutOfRangeException(nameof(alignment))
                };
            }

            double current = start;
            foreach (PowerPointShape shape in ordered) {
                shape.Left= OfficeIMO.OfficeLength.Emus((long)Math.Round(current));
                current += shape.Width.ToEmus() + spacingEmus;
            }

            ApplyCrossAxisAlignment(ordered, PowerPointShapeDistribution.Horizontal, bounds, crossAxisAlignment);
        }

        private static void DistributeVerticalWithSpacingAligned(IReadOnlyList<PowerPointShape> shapes, OfficeRect bounds,
            long spacingEmus, PowerPointShapeAlignment alignment) {
            List<PowerPointShape> ordered = shapes.OrderBy(s => s.Top.ToEmus()).ToList();
            long totalHeight = ordered.Sum(s => s.Height.ToEmus());
            long totalSpacing = spacingEmus * (ordered.Count - 1);
            double blockHeight = totalHeight + totalSpacing;

            double start = bounds.Top.ToEmus();
            if (blockHeight <= bounds.Height.ToEmus()) {
                start = alignment switch {
                    PowerPointShapeAlignment.Top => bounds.Top.ToEmus(),
                    PowerPointShapeAlignment.Middle => bounds.Top.ToEmus() + (bounds.Height.ToEmus() - blockHeight) / 2d,
                    PowerPointShapeAlignment.Bottom => bounds.Bottom.ToEmus() - blockHeight,
                    _ => throw new ArgumentOutOfRangeException(nameof(alignment))
                };
            }

            double current = start;
            foreach (PowerPointShape shape in ordered) {
                shape.Top= OfficeIMO.OfficeLength.Emus((long)Math.Round(current));
                current += shape.Height.ToEmus() + spacingEmus;
            }
        }

        private void DistributeShapesWithSpacingInternal(IEnumerable<PowerPointShape> shapes, PowerPointShapeDistribution distribution,
            OfficeRect bounds, long spacingEmus, PowerPointShapeAlignment alignment,
            PowerPointShapeAlignment? crossAxisAlignment, bool clampSpacingToBounds,
            bool scaleToFitBounds, bool preserveAspect) {
            ArgumentNullException.ThrowIfNull(shapes);
            if (spacingEmus < 0) {
                throw new ArgumentOutOfRangeException("spacing");
            }

            List<PowerPointShape> list = NormalizeShapes(shapes);
            if (list.Count < 2) {
                return;
            }

            ValidateLayoutBounds(bounds);
            ValidateDistributionLayout(distribution, alignment, crossAxisAlignment);
            long effectiveSpacing = ResolveSpacingForBounds(list, distribution, bounds, spacingEmus, clampSpacingToBounds);
            if (scaleToFitBounds) {
                ApplyScaleToFitBounds(list, distribution, bounds, effectiveSpacing, preserveAspect);
            }

            switch (distribution) {
                case PowerPointShapeDistribution.Horizontal:
                    if (crossAxisAlignment.HasValue) {
                        DistributeHorizontalWithSpacingAligned(list, bounds, effectiveSpacing, alignment, crossAxisAlignment.Value);
                    } else {
                        DistributeHorizontalWithSpacingAligned(list, bounds, effectiveSpacing, alignment);
                    }
                    break;
                case PowerPointShapeDistribution.Vertical:
                    if (crossAxisAlignment.HasValue) {
                        DistributeVerticalWithSpacingAligned(list, bounds, effectiveSpacing, alignment, crossAxisAlignment.Value);
                    } else {
                        DistributeVerticalWithSpacingAligned(list, bounds, effectiveSpacing, alignment);
                    }
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(distribution));
            }
        }

        private static long ResolveSpacingForBounds(IReadOnlyList<PowerPointShape> shapes, PowerPointShapeDistribution distribution,
            OfficeRect bounds, long spacingEmus, bool clampSpacingToBounds) {
            if (!clampSpacingToBounds || shapes.Count < 2) {
                return spacingEmus;
            }

            long totalSize = 0;
            for (int i = 0; i < shapes.Count; i++) {
                totalSize += distribution == PowerPointShapeDistribution.Horizontal
                    ? shapes[i].Width.ToEmus()
                    : shapes[i].Height.ToEmus();
            }

            long available = (distribution == PowerPointShapeDistribution.Horizontal ? bounds.Width.ToEmus() : bounds.Height.ToEmus()) - totalSize;
            if (available <= 0) {
                return 0;
            }

            long maxSpacing = (long)Math.Floor(available / (double)(shapes.Count - 1));
            if (maxSpacing < 0) {
                return 0;
            }

            return Math.Min(spacingEmus, maxSpacing);
        }

        private static PowerPointShapeAlignment GetDefaultSpacingAlignment(PowerPointShapeDistribution distribution) {
            return distribution == PowerPointShapeDistribution.Horizontal
                ? PowerPointShapeAlignment.Left
                : PowerPointShapeAlignment.Top;
        }

        private static void ApplyScaleToFitBounds(IReadOnlyList<PowerPointShape> shapes, PowerPointShapeDistribution distribution,
            OfficeRect bounds, long spacingEmus, bool preserveAspect) {
            if (shapes.Count == 0) {
                return;
            }

            long totalSize = 0;
            for (int i = 0; i < shapes.Count; i++) {
                totalSize += distribution == PowerPointShapeDistribution.Horizontal
                    ? shapes[i].Width.ToEmus()
                    : shapes[i].Height.ToEmus();
            }

            long available = (distribution == PowerPointShapeDistribution.Horizontal ? bounds.Width.ToEmus() : bounds.Height.ToEmus())
                - spacingEmus * Math.Max(0, shapes.Count - 1);
            if (totalSize <= 0 || available >= totalSize) {
                return;
            }

            double scale = available <= 0 ? 0d : available / (double)totalSize;
            ScaleShapesForAxis(shapes, distribution == PowerPointShapeDistribution.Horizontal, scale, preserveAspect);
        }

        private static void DistributeVerticalWithSpacingAligned(IReadOnlyList<PowerPointShape> shapes, OfficeRect bounds,
            long spacingEmus, PowerPointShapeAlignment alignment, PowerPointShapeAlignment crossAxisAlignment) {
            List<PowerPointShape> ordered = shapes.OrderBy(s => s.Top.ToEmus()).ToList();
            long totalHeight = ordered.Sum(s => s.Height.ToEmus());
            long totalSpacing = spacingEmus * (ordered.Count - 1);
            double blockHeight = totalHeight + totalSpacing;

            double start = bounds.Top.ToEmus();
            if (blockHeight <= bounds.Height.ToEmus()) {
                start = alignment switch {
                    PowerPointShapeAlignment.Top => bounds.Top.ToEmus(),
                    PowerPointShapeAlignment.Middle => bounds.Top.ToEmus() + (bounds.Height.ToEmus() - blockHeight) / 2d,
                    PowerPointShapeAlignment.Bottom => bounds.Bottom.ToEmus() - blockHeight,
                    _ => throw new ArgumentOutOfRangeException(nameof(alignment))
                };
            }

            double current = start;
            foreach (PowerPointShape shape in ordered) {
                shape.Top= OfficeIMO.OfficeLength.Emus((long)Math.Round(current));
                current += shape.Height.ToEmus() + spacingEmus;
            }

            ApplyCrossAxisAlignment(ordered, PowerPointShapeDistribution.Vertical, bounds, crossAxisAlignment);
        }
    }
}
