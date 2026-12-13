using System.Globalization;

namespace OfficeIMO.Project;

/// <summary>Validated, bounded hierarchy of one lookup table.</summary>
internal sealed class ProjectLookupTableIndex {
    private readonly ProjectLookupTable _definition;
    private readonly Dictionary<int, ProjectLookupValue> _values = new();
    private readonly HashSet<int> _parents = new();
    private readonly ProjectLookupMask[] _masks;
    internal ProjectLookupTableIndex(ProjectLookupTable definition, CancellationToken token = default) {
        _definition = definition;
        token.ThrowIfCancellationRequested();
        if (definition.Masks.Count > 64) throw new InvalidDataException("Outline-code masks exceed 64 levels.");
        _masks = definition.Masks.OrderBy(m => m.Level).ToArray();
        if (_masks.Length > 64) throw new InvalidDataException("Outline-code masks exceed 64 levels.");
        for (int i = 0; i < _masks.Length; i++) {
            var mask = _masks[i];
            if (mask.Level != i + 1 || mask.Type is not (ProjectLookupMaskType.Numbers or ProjectLookupMaskType.UppercaseLetters or ProjectLookupMaskType.LowercaseLetters or ProjectLookupMaskType.Characters) || !mask.Length.HasValue || mask.Length < 0 || mask.Length > 4096)
                throw new InvalidDataException("Outline-code masks require consecutive levels, a supported character type and explicit nonnegative bounded lengths.");
        }
        foreach (var value in definition.Values) {
            token.ThrowIfCancellationRequested();
            if (!value.Id.HasValue || value.Id <= 0 || _values.ContainsKey(value.Id.Value))
                throw new InvalidDataException("Outline-code lookup values require unique positive identities.");
            _values.Add(value.Id.Value, value);
            if (value.ParentId > 0) _parents.Add(value.ParentId.Value);
            if (value.ParentId < 0) throw new InvalidDataException("Outline-code parent identities cannot be negative.");
        }
        foreach (int parent in _parents)
            if (!_values.ContainsKey(parent)) throw new InvalidDataException("An outline-code parent identity is missing.");
        var guids = new HashSet<Guid>();
        foreach (var value in definition.Values) {
            token.ThrowIfCancellationRequested();
            if (value.Guid is Guid guid && !guids.Add(guid))
                throw new InvalidDataException("Lookup value GUIDs must be unique.");
            _ = Chain(value);
        }
    }
    internal ProjectLookupValue Resolve(ProjectCustomFieldValue reference) {
        if (!int.TryParse(reference.ValueId, NumberStyles.None, CultureInfo.InvariantCulture, out int id) || !_values.TryGetValue(id, out var value))
            throw new InvalidDataException("An outline-code selection has no matching lookup value.");
        if (reference.ValueGuid != null && reference.ValueGuid != value.Guid)
            throw new InvalidDataException("An outline-code selection's ID and GUID disagree.");
        return value;
    }
    internal string Text(ProjectLookupValue value, bool selection) {
        var chain = Chain(value);
        if (selection && _definition.LeafOnly == true && _parents.Contains(value.Id!.Value))
            throw new InvalidDataException("This outline-code field requires a leaf value.");
        if (selection && _definition.AllLevelsRequired == true && chain.Count != _masks.Length)
            throw new InvalidDataException("This outline-code field requires every mask level.");
        var pieces = new List<string>(); int length = 0;
        for (int i = 0; i < chain.Count; i++) {
            var current = chain[i];
            if (current.Type.HasValue && current.Type != ProjectLookupValueType.Text)
                throw new NotSupportedException("Outline-code text evaluation requires text lookup components.");
            string component = current.Value ?? throw new InvalidDataException("An outline-code component has no value.");
            if (component.Length == 0) throw new InvalidDataException("An outline-code component cannot be empty.");
            if (_masks.Length > 0) {
                if (i >= _masks.Length) throw new InvalidDataException("The outline-code hierarchy exceeds its masks.");
                var mask = _masks[i];
                if (mask.Length > 0 && component.Length != mask.Length ||
                    component.Any(c => mask.Type == ProjectLookupMaskType.Numbers ? c < '0' || c > '9' : mask.Type == ProjectLookupMaskType.UppercaseLetters ? !char.IsUpper(c) : mask.Type == ProjectLookupMaskType.LowercaseLetters && !char.IsLower(c)))
                    throw new InvalidDataException("An outline-code component does not match its mask.");
            }
            if (i > 0) pieces.Add(_masks.Length == 0 ? "." : _masks[i - 1].Separator ?? ".");
            pieces.Add(component); length += component.Length + (i > 0 ? pieces[pieces.Count - 2].Length : 0);
            if (length > 4096) throw new InvalidDataException("The outline-code text exceeds 4096 characters.");
        }
        return string.Concat(pieces);
    }
    private List<ProjectLookupValue> Chain(ProjectLookupValue value) {
        var chain = new List<ProjectLookupValue>(); var visited = new HashSet<int>();
        while (true) {
            if (!value.Id.HasValue || !_values.TryGetValue(value.Id.Value, out var member) || member != value)
                throw new ArgumentException("The value does not belong to this outline-code table.");
            if (chain.Count >= 64 || !visited.Add(value.Id.Value))
                throw new InvalidDataException("The outline-code hierarchy has a cycle or exceeds 64 levels.");
            chain.Add(value);
            if ((value.ParentId ?? 0) == 0) break;
            value = _values[value.ParentId!.Value];
        }
        chain.Reverse(); return chain;
    }
}
