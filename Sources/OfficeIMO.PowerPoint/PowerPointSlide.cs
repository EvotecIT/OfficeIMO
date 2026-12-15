using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents a single slide in a presentation.
    /// </summary>
    public sealed partial class PowerPointSlide {
        private readonly List<PowerPointShape> _shapes = new();
        private PowerPointNotes? _notes;
        private bool _shapesLoaded;
        private uint _nextShapeId = 2;
        private bool _shapeIdsExhausted;
        private bool _shapeIdsResolved;
        private const string P14Namespace = "http://schemas.microsoft.com/office/powerpoint/2010/main";
        private const string P159Namespace = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";
        private const string MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

        internal PowerPointSlide(PowerPointDocument presentation, string partName) {
            OwnerDocument = presentation;
            PackagePartName = partName;
        }

        internal PowerPointDocument OwnerDocument { get; }

        /// <summary>The slide's part name in the package.</summary>
        internal string PackagePartName { get; }

        /// <summary>Whether the slide was removed while it worked on the package; it no longer reads or edits a part there.</summary>
        internal bool RemovedFromPackage { get; set; }

        /// <summary>
        ///     Collection of shapes on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointShape> Shapes => ShapeList;

        /// <summary>
        ///     Gets all textbox shapes on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointTextBox> TextBoxes => ShapeList.OfType<PowerPointTextBox>().ToArray();

        /// <summary>
        ///     Gets all image shapes on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointImage> Images => ShapeList.OfType<PowerPointImage>().ToArray();

        /// <summary>
        ///     Gets all embedded audio and video media shapes on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointMedia> Media => ShapeList.OfType<PowerPointMedia>().ToArray();

        /// <summary>
        ///     Gets all table shapes on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointTable> Tables => ShapeList.OfType<PowerPointTable>().ToArray();

        /// <summary>
        ///     Gets the charts placed directly on the slide; charts inside groups are listed by <see cref="AllCharts"/>.
        /// </summary>
        public IReadOnlyList<PowerPointChart> Charts => ShapeList.OfType<PowerPointChart>().ToArray();

        /// <summary>
        ///     Gets every chart on the slide in drawing order, including charts inside groups and hidden charts.
        /// </summary>
        public IReadOnlyList<PowerPointChart> AllCharts =>
            EnumerateShapesDeep(ShapeList, includeHidden: true).OfType<PowerPointChart>().ToList().AsReadOnly();

        /// <summary>
        ///     Gets all SmartArt diagrams on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointSmartArt> SmartArts => ShapeList.OfType<PowerPointSmartArt>().ToArray();

        /// <summary>
        ///     Gets the embedded and linked objects on the slide.
        /// </summary>
        public IReadOnlyList<PowerPointEmbeddedObject> EmbeddedObjects =>
            ShapeList.OfType<PowerPointEmbeddedObject>().ToArray();

        /// <summary>
        ///     Retrieves shapes that are within or intersect the provided bounds.
        /// </summary>
        public IReadOnlyList<PowerPointShape> GetShapesInBounds(OfficeRect bounds, bool includePartial) {
            if (includePartial) {
                return ShapeList
                    .Where(shape =>
                        shape.Right.ToEmus() >= bounds.Left.ToEmus() &&
                        shape.Left.ToEmus() <= bounds.Right.ToEmus() &&
                        shape.Bottom.ToEmus() >= bounds.Top.ToEmus() &&
                        shape.Top.ToEmus() <= bounds.Bottom.ToEmus())
                    .ToList();
            }

            return ShapeList
                .Where(shape =>
                    shape.Left.ToEmus() >= bounds.Left.ToEmus() &&
                    shape.Top.ToEmus() >= bounds.Top.ToEmus() &&
                    shape.Right.ToEmus() <= bounds.Right.ToEmus() &&
                    shape.Bottom.ToEmus() <= bounds.Bottom.ToEmus())
                .ToList();
        }

        /// <summary>Retrieves shapes using an explicit position and size.</summary>
        public IReadOnlyList<PowerPointShape> GetShapesInBounds(OfficeLength left, OfficeLength top,
            OfficeLength width, OfficeLength height, bool includePartial = true) =>
            GetShapesInBounds(new OfficeRect(left, top, width, height), includePartial);

        /// <summary>
        ///     Notes associated with the slide.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public PowerPointNotes Notes => _notes ??= new PowerPointNotes(this);

        private List<PowerPointShape> ShapeList {
            get {
                EnsureShapesLoaded();
                return _shapes;
            }
        }

        private void EnsureShapesLoaded() {
            if (_shapesLoaded) return;

            _shapesLoaded = true;
            try {
                LoadPackageShapes();
            } catch {
                _shapes.Clear();
                _notes = null;
                _nextShapeId = 2;
                _shapeIdsExhausted = false;
                _shapeIdsResolved = false;
                _shapesLoaded = false;
                throw;
            }
        }

        private T TrackShape<T>(T shape) where T : PowerPointShape {
            ShapeList.Add(shape);
            return shape;
        }

        internal void ReserveShapeIdsThrough(uint nextShapeId) {
            EnsureShapeIdsResolved();
            if (_shapeIdsExhausted) return;
            if (nextShapeId > _nextShapeId) _nextShapeId = nextShapeId;
        }

        private uint AllocateShapeId() => AllocateShapeIds(1);

        private uint AllocateShapeIds(int count) {
            EnsureShapeIdsResolved();
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(count);
            ulong lastShapeId = (ulong)_nextShapeId
                + unchecked((uint)count) - 1UL;
            if (_shapeIdsExhausted || lastShapeId > uint.MaxValue) {
                throw new InvalidOperationException(
                    "The slide shape identifier space is exhausted.");
            }
            uint firstShapeId = _nextShapeId;
            if (lastShapeId == uint.MaxValue) {
                _shapeIdsExhausted = true;
            } else {
                _nextShapeId = unchecked((uint)lastShapeId + 1U);
            }
            return firstShapeId;
        }

        private string GenerateUniqueName(string baseName) {
            List<PowerPointShape> shapes = ShapeList;
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (PowerPointShape shape in shapes) {
                if (shape.Name is string existing) names.Add(existing);
            }

            int index = 1;
            string name;
            do {
                name = baseName + " " + index++;
            } while (names.Contains(name));

            return name;
        }

        /// <summary>
        ///     Finds the next free shape ID on first allocation. Reading a slide never needs it, and the scan
        ///     walks every drawing ID in the tree, including grouped and nested shapes.
        /// </summary>
        private void EnsureShapeIdsResolved() {
            EnsureShapesLoaded();
            if (_shapeIdsResolved) return;

            uint maxId = 1;
            if (TryGetPackageMaxShapeId(out uint packageMax)) {
                maxId = Math.Max(maxId, packageMax);
            } else {
                const int p = OfficeXmlNamespaces.PresentationML;
                foreach (OfficeXmlNode properties in ReadShapeTree().ContentDescendants(p, "cNvPr")) {
                    maxId = Math.Max(maxId, properties.UInt32Attribute("id") ?? 0U);
                }
            }

            if (maxId == uint.MaxValue) {
                _nextShapeId = uint.MaxValue;
                _shapeIdsExhausted = true;
            } else {
                _nextShapeId = maxId + 1U;
            }
            _shapeIdsResolved = true;
        }

        private OfficeXmlNode ReadShapeTree() {
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode root = PartRef.Root;
            if (root.IsNone) throw new InvalidOperationException("Slide is null.");
            return root.Child(p, "cSld").Child(p, "spTree");
        }
    }
}
