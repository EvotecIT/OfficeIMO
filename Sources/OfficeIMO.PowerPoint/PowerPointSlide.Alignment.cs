namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>Aligns shapes within a region.</summary>
        /// <param name="shapes">Shapes to arrange; null entries are ignored.</param>
        /// <param name="alignment">Alignment within the region on the applicable axis.</param>
        /// <param name="bounds">Region to align within. Null uses the bounds of the shapes themselves; use <see cref="GetContentBox"/> for the slide.</param>
        public void AlignShapes(IEnumerable<PowerPointShape> shapes, PowerPointShapeAlignment alignment, OfficeRect? bounds = null) {
            ArgumentNullException.ThrowIfNull(shapes);

            List<PowerPointShape> list = NormalizeShapes(shapes);
            if (list.Count == 0) {
                return;
            }

            OfficeRect region = bounds ?? GetSelectionBounds(list);
            ValidateLayoutBounds(region);
            if (alignment < PowerPointShapeAlignment.Left || alignment > PowerPointShapeAlignment.Bottom) {
                throw new ArgumentOutOfRangeException(nameof(alignment));
            }

            foreach (PowerPointShape shape in list) {
                AlignShape(shape, alignment, region);
            }
        }

        private static void AlignShape(PowerPointShape shape, PowerPointShapeAlignment alignment, OfficeRect bounds) {
            switch (alignment) {
                case PowerPointShapeAlignment.Left:
                    shape.Left = OfficeLength.Emus(bounds.Left.ToEmus());
                    break;
                case PowerPointShapeAlignment.Center:
                    shape.Left = OfficeLength.Emus(bounds.Left.ToEmus() + (long)Math.Round((bounds.Width.ToEmus() - shape.Width.ToEmus()) / 2d));
                    break;
                case PowerPointShapeAlignment.Right:
                    shape.Left = OfficeLength.Emus(bounds.Right.ToEmus() - shape.Width.ToEmus());
                    break;
                case PowerPointShapeAlignment.Top:
                    shape.Top = OfficeLength.Emus(bounds.Top.ToEmus());
                    break;
                case PowerPointShapeAlignment.Middle:
                    shape.Top = OfficeLength.Emus(bounds.Top.ToEmus() + (long)Math.Round((bounds.Height.ToEmus() - shape.Height.ToEmus()) / 2d));
                    break;
                case PowerPointShapeAlignment.Bottom:
                    shape.Top = OfficeLength.Emus(bounds.Bottom.ToEmus() - shape.Height.ToEmus());
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(alignment));
            }
        }

        /// <summary>Gets the slide region inside a margin on every side.</summary>
        /// <param name="margin">Nonnegative inset on every side of the slide. The default returns the whole slide.</param>
        /// <remarks>A slide that does not belong to a presentation uses the bounds of its shapes.</remarks>
        public OfficeRect GetContentBox(OfficeLength margin = default) => GetSlideContentBounds(margin);

        /// <summary>Distributes shapes evenly within a region.</summary>
        /// <param name="shapes">Shapes to arrange; null entries are ignored.</param>
        /// <param name="distribution">Axis along which shapes are distributed.</param>
        /// <param name="bounds">Region to distribute within. Null uses the bounds of the shapes themselves.</param>
        /// <param name="crossAxisAlignment">Optional alignment on the axis perpendicular to the distribution.</param>
        public void DistributeShapes(IEnumerable<PowerPointShape> shapes, PowerPointShapeDistribution distribution,
            OfficeRect? bounds = null, PowerPointShapeAlignment? crossAxisAlignment = null) {
            ArgumentNullException.ThrowIfNull(shapes);

            List<PowerPointShape> list = NormalizeShapes(shapes);
            if (list.Count == 0 || (list.Count < 2 && crossAxisAlignment == null)) {
                return;
            }

            OfficeRect region = bounds ?? GetSelectionBounds(list);
            ValidateLayoutBounds(region);
            ValidateDistributionLayout(distribution, crossAxisAlignment: crossAxisAlignment);
            if (list.Count >= 2) {
                switch (distribution) {
                    case PowerPointShapeDistribution.Horizontal:
                        DistributeHorizontal(list, region);
                        break;
                    case PowerPointShapeDistribution.Vertical:
                        DistributeVertical(list, region);
                        break;
                    default:
                        throw new ArgumentOutOfRangeException(nameof(distribution));
                }
            }
            if (crossAxisAlignment.HasValue) {
                ApplyCrossAxisAlignment(list, distribution, region, crossAxisAlignment.Value);
            }
        }

        // Validate both axes before distribution or scaling changes a shape.
        private static void ValidateDistributionLayout(PowerPointShapeDistribution distribution,
            PowerPointShapeAlignment? alignment = null, PowerPointShapeAlignment? crossAxisAlignment = null) {
            if (distribution != PowerPointShapeDistribution.Horizontal && distribution != PowerPointShapeDistribution.Vertical) {
                throw new ArgumentOutOfRangeException(nameof(distribution));
            }
            bool horizontal = distribution == PowerPointShapeDistribution.Horizontal;
            if (alignment.HasValue && !IsLayoutAlignment(alignment.Value, horizontal)) {
                throw new ArgumentOutOfRangeException(nameof(alignment));
            }
            if (crossAxisAlignment.HasValue && !IsLayoutAlignment(crossAxisAlignment.Value, !horizontal)) {
                throw new ArgumentOutOfRangeException(nameof(crossAxisAlignment));
            }
        }

        private static bool IsLayoutAlignment(PowerPointShapeAlignment alignment, bool horizontal) {
            return horizontal
                ? alignment == PowerPointShapeAlignment.Left || alignment == PowerPointShapeAlignment.Center || alignment == PowerPointShapeAlignment.Right
                : alignment == PowerPointShapeAlignment.Top || alignment == PowerPointShapeAlignment.Middle || alignment == PowerPointShapeAlignment.Bottom;
        }

        private static void ValidateLayoutBounds(OfficeRect bounds) {
            if (bounds.Width < OfficeLength.Zero || bounds.Height < OfficeLength.Zero) {
                throw new ArgumentOutOfRangeException(nameof(bounds), "Layout dimensions cannot be negative.");
            }
            // Evaluate checked edges before any shape is repositioned.
            _ = bounds.Right;
            _ = bounds.Bottom;
        }

        private static List<PowerPointShape> NormalizeShapes(IEnumerable<PowerPointShape> shapes) {
            return shapes.Where(s => s != null).ToList();
        }

        private static OfficeRect GetSelectionBounds(IEnumerable<PowerPointShape> shapes) {
            ArgumentNullException.ThrowIfNull(shapes);

            List<PowerPointShape> list = NormalizeShapes(shapes);
            if (list.Count == 0) {
                return new OfficeRect(OfficeIMO.OfficeLength.Emus(0),OfficeIMO.OfficeLength.Emus(0),OfficeIMO.OfficeLength.Emus(0),OfficeIMO.OfficeLength.Emus(0));
            }

            long left = list.Min(s => s.Left.ToEmus());
            long top = list.Min(s => s.Top.ToEmus());
            long right = list.Max(s => s.Left.ToEmus() + s.Width.ToEmus());
            long bottom = list.Max(s => s.Top.ToEmus() + s.Height.ToEmus());
            return new OfficeRect(OfficeIMO.OfficeLength.Emus(left),OfficeIMO.OfficeLength.Emus(top),OfficeIMO.OfficeLength.Emus(right - left),OfficeIMO.OfficeLength.Emus(bottom - top));
        }

        private OfficeRect GetSlideBounds() =>
            OwnerDocument is { } document
                ? new OfficeRect(OfficeLength.Zero, OfficeLength.Zero, document.SlideSize.Width, document.SlideSize.Height)
                : GetSelectionBounds(ShapeList);

        private static void DistributeHorizontal(IReadOnlyList<PowerPointShape> shapes, OfficeRect bounds) {
            List<PowerPointShape> ordered = shapes.OrderBy(s => s.Left.ToEmus()).ToList();
            long totalWidth = ordered.Sum(s => s.Width.ToEmus());
            double available = bounds.Width.ToEmus() - totalWidth;
            double gap = ordered.Count > 1 ? available / (ordered.Count - 1) : 0d;

            double current = bounds.Left.ToEmus();
            for (int i = 0; i < ordered.Count; i++) {
                PowerPointShape shape = ordered[i];
                if (i == ordered.Count - 1 && ordered.Count > 1) {
                    shape.Left= OfficeIMO.OfficeLength.Emus(bounds.Right.ToEmus() - shape.Width.ToEmus());
                } else {
                    shape.Left= OfficeIMO.OfficeLength.Emus((long)Math.Round(current));
                }
                current += shape.Width.ToEmus() + gap;
            }
        }

        private static void DistributeVertical(IReadOnlyList<PowerPointShape> shapes, OfficeRect bounds) {
            List<PowerPointShape> ordered = shapes.OrderBy(s => s.Top.ToEmus()).ToList();
            long totalHeight = ordered.Sum(s => s.Height.ToEmus());
            double available = bounds.Height.ToEmus() - totalHeight;
            double gap = ordered.Count > 1 ? available / (ordered.Count - 1) : 0d;

            double current = bounds.Top.ToEmus();
            for (int i = 0; i < ordered.Count; i++) {
                PowerPointShape shape = ordered[i];
                if (i == ordered.Count - 1 && ordered.Count > 1) {
                    shape.Top= OfficeIMO.OfficeLength.Emus(bounds.Bottom.ToEmus() - shape.Height.ToEmus());
                } else {
                    shape.Top= OfficeIMO.OfficeLength.Emus((long)Math.Round(current));
                }
                current += shape.Height.ToEmus() + gap;
            }
        }

        private static void ApplyCrossAxisAlignment(IReadOnlyList<PowerPointShape> shapes, PowerPointShapeDistribution distribution,
            OfficeRect bounds, PowerPointShapeAlignment alignment) {
            switch (distribution) {
                case PowerPointShapeDistribution.Horizontal:
                    foreach (PowerPointShape shape in shapes) {
                        shape.Top= OfficeIMO.OfficeLength.Emus(ResolveCrossAxisTop(bounds, shape, alignment));
                    }
                    break;
                case PowerPointShapeDistribution.Vertical:
                    foreach (PowerPointShape shape in shapes) {
                        shape.Left= OfficeIMO.OfficeLength.Emus(ResolveCrossAxisLeft(bounds, shape, alignment));
                    }
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(distribution));
            }
        }

        private static long ResolveCrossAxisTop(OfficeRect bounds, PowerPointShape shape,
            PowerPointShapeAlignment alignment) {
            return alignment switch {
                PowerPointShapeAlignment.Top => bounds.Top.ToEmus(),
                PowerPointShapeAlignment.Middle => bounds.Top.ToEmus() + (long)Math.Round((bounds.Height.ToEmus() - shape.Height.ToEmus()) / 2d),
                PowerPointShapeAlignment.Bottom => bounds.Bottom.ToEmus() - shape.Height.ToEmus(),
                _ => throw new ArgumentOutOfRangeException(nameof(alignment),
                    "Horizontal distribution supports Top, Middle, or Bottom alignment.")
            };
        }

        private static long ResolveCrossAxisLeft(OfficeRect bounds, PowerPointShape shape,
            PowerPointShapeAlignment alignment) {
            return alignment switch {
                PowerPointShapeAlignment.Left => bounds.Left.ToEmus(),
                PowerPointShapeAlignment.Center => bounds.Left.ToEmus() + (long)Math.Round((bounds.Width.ToEmus() - shape.Width.ToEmus()) / 2d),
                PowerPointShapeAlignment.Right => bounds.Right.ToEmus() - shape.Width.ToEmus(),
                _ => throw new ArgumentOutOfRangeException(nameof(alignment),
                    "Vertical distribution supports Left, Center, or Right alignment.")
            };
        }
    }
}
