namespace OfficeIMO.Html;

/// <summary>
/// The visuals of one finished table row, kept as the values that differ from other rows and built again on every read.
/// Reads give equal visuals, but not the same instances, so nothing may be recorded on them.
/// </summary>
internal sealed class HtmlRenderPackedVisuals : IReadOnlyList<HtmlRenderVisual> {
    private readonly Pattern[] _patterns;
    private readonly double[] _numbers;
    private readonly int[] _ids;
    private readonly object?[] _objects;

    private HtmlRenderPackedVisuals(Writer packer, Pattern[] patterns, double[] numbers, int[] ids, object?[] objects) {
        Packer = packer;
        _patterns = patterns;
        _numbers = numbers;
        _ids = ids;
        _objects = objects;
    }

    /// <summary>The writer that packed this row, which packs its fragments as well.</summary>
    internal Writer Packer { get; }

    public int Count => _patterns.Length;

    public HtmlRenderVisual this[int index] {
        get {
            var reader = new Reader(this);
            for (int before = 0; before < index; before++) reader.Skip(_patterns[before]);
            return reader.Read(_patterns[index]);
        }
    }

    public IEnumerator<HtmlRenderVisual> GetEnumerator() => ((IEnumerable<HtmlRenderVisual>)ToArray()).GetEnumerator();

    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

    internal HtmlRenderVisual[] ToArray() {
        var visuals = new HtmlRenderVisual[_patterns.Length];
        var reader = new Reader(this);
        for (int index = 0; index < visuals.Length; index++) visuals[index] = reader.Read(_patterns[index]);
        return visuals;
    }

    /// <summary>One value of a visual comes from the template, from a new value of the row, or from an earlier value of the row.</summary>
    private const int FromTemplate = -1;
    private const int NewValue = -2;
    private const int NewId = int.MinValue;

    /// <summary>The visuals first seen with one structure in one place of a row.</summary>
    private sealed class Template {
        internal Template(int[] structure, double[] numbers, object?[] objects, int idCount) {
            Structure = structure;
            Numbers = numbers;
            Objects = objects;
            var allNumbers = new int[numbers.Length];
            var allIds = new int[idCount];
            var allObjects = new int[objects.Length];
            for (int index = 0; index < allNumbers.Length; index++) allNumbers[index] = NewValue;
            for (int index = 0; index < allIds.Length; index++) allIds[index] = NewId;
            for (int index = 0; index < allObjects.Length; index++) allObjects[index] = NewValue;
            Everything = new Pattern(this, allNumbers, allIds, allObjects);
        }

        internal int[] Structure { get; }
        internal double[] Numbers { get; }
        internal object?[] Objects { get; }
        internal Dictionary<int, Pattern> Patterns { get; } = new();
        /// <summary>Takes every value from the row, for a visual that fits no kept pattern.</summary>
        internal Pattern Everything { get; }
    }

    /// <summary>Where each value of a visual comes from. Most rows of a table share the patterns of their cells.</summary>
    private sealed class Pattern {
        internal Pattern(Template template, int[] numbers, int[] ids, int[] objects) {
            Template = template;
            Numbers = numbers;
            Ids = ids;
            Objects = objects;
            foreach (int source in numbers) if (source == NewValue) NewNumbers++;
            foreach (int source in objects) if (source == NewValue) NewObjects++;
            foreach (int source in ids) {
                if (source == NewId) {
                    NewIds++;
                    IdStep = 0;
                } else {
                    IdStep = unchecked(IdStep + source);
                }
            }
        }

        internal Template Template { get; }
        internal int[] Numbers { get; }
        internal int[] Ids { get; }
        internal int[] Objects { get; }
        internal int NewNumbers { get; }
        internal int NewIds { get; }
        internal int NewObjects { get; }
        /// <summary>The distance of the last id from the last new id, or from the id before this visual.</summary>
        internal int IdStep { get; }
    }

    /// <summary>Gives a visual its values in the order in which it wrote them.</summary>
    internal sealed class Reader {
        private readonly HtmlRenderPackedVisuals _row;
        private Pattern _pattern = null!;
        private int _numbers, _ids, _objects, _lastId;
        private int _structure, _number, _id, _object;

        internal Reader(HtmlRenderPackedVisuals row) => _row = row;

        internal int Structure() => _pattern.Template.Structure[_structure++];

        internal double Number() {
            int source = _pattern.Numbers[_number++];
            return source == FromTemplate ? _pattern.Template.Numbers[_number - 1]
                : _row._numbers[source == NewValue ? _numbers++ : source];
        }

        internal int Id() {
            int step = _pattern.Ids[_id++];
            return _lastId = step == NewId ? _row._ids[_ids++] : unchecked(_lastId + step);
        }

        internal object? Object() =>
            _pattern.Objects[_object++] == FromTemplate ? _pattern.Template.Objects[_object - 1] : _row._objects[_objects++];

        internal void Skip(object pattern) {
            var skipped = (Pattern)pattern;
            _numbers += skipped.NewNumbers;
            _objects += skipped.NewObjects;
            _ids += skipped.NewIds;
            _lastId = unchecked((skipped.NewIds > 0 ? _row._ids[_ids - 1] : _lastId) + skipped.IdStep);
        }

        internal HtmlRenderVisual Read(object pattern) {
            _pattern = (Pattern)pattern;
            _structure = _number = _id = _object = 0;
            return HtmlRenderVisual.Unpack(this);
        }
    }

    /// <summary>Packs the rows of one document, which share what they repeat.</summary>
    internal sealed class Writer {
        private const int MaximumTemplates = 4096;
        private const int MaximumPatternsPerTemplate = 512;
        // The positions that cells share are among the first values of a row.
        private const int MaximumComparedNumbers = 16;
        private const int MaximumIdStep = 256;

        private readonly Dictionary<int, List<Template>> _templates = new();
        private readonly Dictionary<object, object> _shared = new();
        private readonly List<int> _structure = new();
        private readonly List<double> _numbers = new();
        private readonly List<int> _ids = new();
        private readonly List<object?> _objects = new();
        private readonly List<Pattern> _rowPatterns = new();
        private readonly List<double> _rowNumbers = new();
        private readonly List<int> _rowIds = new();
        private readonly List<object?> _rowObjects = new();
        private int[] _numberSources = Array.Empty<int>();
        private int[] _idSources = Array.Empty<int>();
        private int[] _objectSources = Array.Empty<int>();
        private int _templateCount;
        private int _lastId;

        internal void Structure(int value) => _structure.Add(value);
        internal void Number(double value) => _numbers.Add(value);
        internal void Id(int value) => _ids.Add(value);
        internal void Object(object? value) => _objects.Add(value);

        /// <summary>One instance for all equal immutable values, so that rows can take it from their template.</summary>
        internal T Shared<T>(T value) where T : class {
            if (_shared.TryGetValue(value, out object? found)) return (T)found;
            if (_shared.Count < MaximumTemplates) _shared.Add(value, value);
            return value;
        }

        /// <summary>Packs the visuals, or returns null when one of them has to stay as it is.</summary>
        internal HtmlRenderPackedVisuals? TryPack(IReadOnlyList<HtmlRenderVisual> visuals) {
            _rowPatterns.Clear();
            _rowNumbers.Clear();
            _rowIds.Clear();
            _rowObjects.Clear();
            _lastId = 0;
            for (int index = 0; index < visuals.Count; index++) {
                _structure.Clear();
                _numbers.Clear();
                _ids.Clear();
                _objects.Clear();
                _structure.Add(index);
                if (!visuals[index].TryPack(this) || FindTemplate() is not { } template) return null;
                _rowPatterns.Add(AddValues(template));
            }
            return new HtmlRenderPackedVisuals(this, _rowPatterns.ToArray(), _rowNumbers.ToArray(), _rowIds.ToArray(), _rowObjects.ToArray());
        }

        private Template? FindTemplate() {
            int hash = _structure.Count;
            foreach (int value in _structure) hash = unchecked(hash * 31 + value);
            if (!_templates.TryGetValue(hash, out List<Template>? templates)) _templates.Add(hash, templates = new List<Template>());
            foreach (Template template in templates) if (Same(template.Structure, _structure)) return template;
            if (_templateCount >= MaximumTemplates) return null;
            _templateCount++;
            var added = new Template(_structure.ToArray(), _numbers.ToArray(), _objects.ToArray(), _ids.Count);
            templates.Add(added);
            return added;
        }

        private Pattern AddValues(Template template) {
            if (_numberSources.Length < _numbers.Count) _numberSources = new int[_numbers.Count * 2];
            if (_idSources.Length < _ids.Count) _idSources = new int[_ids.Count * 2];
            if (_objectSources.Length < _objects.Count) _objectSources = new int[_objects.Count * 2];
            int numberCount = _rowNumbers.Count, idCount = _rowIds.Count, objectCount = _rowObjects.Count, lastId = _lastId;
            for (int index = 0; index < _numbers.Count; index++) _numberSources[index] = AddNumber(_numbers[index], template.Numbers[index]);
            for (int index = 0; index < _ids.Count; index++) _idSources[index] = AddId(_ids[index]);
            for (int index = 0; index < _objects.Count; index++) {
                object? value = _objects[index], repeated = template.Objects[index];
                bool same = ReferenceEquals(value, repeated)
                    || value is string text && repeated is string other && string.Equals(text, other, StringComparison.Ordinal);
                if (!same) _rowObjects.Add(value);
                _objectSources[index] = same ? FromTemplate : NewValue;
            }
            int hash = 17;
            for (int index = 0; index < _numbers.Count; index++) hash = unchecked(hash * 31 + _numberSources[index]);
            for (int index = 0; index < _ids.Count; index++) hash = unchecked(hash * 31 + _idSources[index]);
            for (int index = 0; index < _objects.Count; index++) hash = unchecked(hash * 31 + _objectSources[index]);
            bool known = template.Patterns.TryGetValue(hash, out Pattern? pattern);
            if (known && Same(pattern!.Numbers, _numberSources) && Same(pattern.Ids, _idSources) && Same(pattern.Objects, _objectSources)) return pattern;
            if (!known && template.Patterns.Count < MaximumPatternsPerTemplate) {
                var added = new Pattern(template, _numberSources.AsSpan(0, _numbers.Count).ToArray(),
                    _idSources.AsSpan(0, _ids.Count).ToArray(), _objectSources.AsSpan(0, _objects.Count).ToArray());
                template.Patterns.Add(hash, added);
                return added;
            }
            _rowNumbers.RemoveRange(numberCount, _rowNumbers.Count - numberCount);
            _rowIds.RemoveRange(idCount, _rowIds.Count - idCount);
            _rowObjects.RemoveRange(objectCount, _rowObjects.Count - objectCount);
            _rowNumbers.AddRange(_numbers);
            _rowIds.AddRange(_ids);
            _rowObjects.AddRange(_objects);
            _lastId = _ids.Count > 0 ? _ids[_ids.Count - 1] : lastId;
            return template.Everything;
        }

        private int AddNumber(double value, double repeated) {
            // Compared by bits: a read has to give back the sign of a zero as well.
            long bits = BitConverter.DoubleToInt64Bits(value);
            if (bits == BitConverter.DoubleToInt64Bits(repeated)) return FromTemplate;
            int compared = Math.Min(_rowNumbers.Count, MaximumComparedNumbers);
            for (int index = 0; index < compared; index++) {
                if (bits == BitConverter.DoubleToInt64Bits(_rowNumbers[index])) return index;
            }
            _rowNumbers.Add(value);
            return NewValue;
        }

        private int AddId(int value) {
            long step = (long)value - _lastId;
            bool isNew = _rowIds.Count == 0 || Math.Abs(step) > MaximumIdStep;
            if (isNew) _rowIds.Add(value);
            _lastId = value;
            return isNew ? NewId : (int)step;
        }

        private static bool Same(int[] kept, List<int> values) {
            if (kept.Length != values.Count) return false;
            for (int index = 0; index < kept.Length; index++) if (kept[index] != values[index]) return false;
            return true;
        }

        private static bool Same(int[] kept, int[] values) {
            for (int index = 0; index < kept.Length; index++) if (kept[index] != values[index]) return false;
            return true;
        }
    }
}
