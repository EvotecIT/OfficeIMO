namespace OfficeIMO.Json;

/// <summary>
/// JSON Merge Patch (RFC 7396): a patch shaped like the document it changes. Its members replace or add members,
/// <c>null</c> removes one, nested objects merge, and arrays are replaced whole.
/// </summary>
public static class JsonMergePatch {
    /// <summary>Stands for a target or source that has no such member; like any value but an object, it has nothing to merge with.</summary>
    private static readonly JsonData Nothing = JsonData.CreateNull();

    /// <summary>Applies a merge patch and returns the result; the target stays as it is.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="target"/> or <paramref name="patch"/> is null.</exception>
    public static JsonData Apply(JsonData target, JsonData patch) {
        if (target is null) throw new ArgumentNullException(nameof(target));
        if (patch is null) throw new ArgumentNullException(nameof(patch));
        return Merge(target, patch, NewCache());
    }

    /// <summary>Builds the merge patch that turns <paramref name="source"/> into <paramref name="target"/>.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> or <paramref name="target"/> is null.</exception>
    /// <exception cref="ArgumentException">
    /// The target gives an object member the value null, which a merge patch can only remove. <see cref="JsonPatch"/> can set it.
    /// </exception>
    public static JsonData Create(JsonData source, JsonData target) {
        if (source is null) throw new ArgumentNullException(nameof(source));
        if (target is null) throw new ArgumentNullException(nameof(target));
        return Difference(source, target, NewCache());
    }

    // Values can share subtrees, as YAML aliases do. Keeping the result for each pair of objects keeps the sharing, so the
    // work follows the number of distinct objects rather than the size of the document written out.
    private static Dictionary<KeyValuePair<JsonData, JsonData>, JsonData> NewCache() => new Dictionary<KeyValuePair<JsonData, JsonData>, JsonData>(PairComparer.Instance);

    private static JsonData Merge(JsonData target, JsonData patch, Dictionary<KeyValuePair<JsonData, JsonData>, JsonData> done) {
        if (patch.Kind != JsonDataKind.Object) return patch;
        var pair = new KeyValuePair<JsonData, JsonData>(target, patch);
        if (done.TryGetValue(pair, out JsonData? known)) return known;
        var members = new List<KeyValuePair<string, JsonData>>();
        bool merging = target.Kind == JsonDataKind.Object;
        if (merging) {
            foreach (KeyValuePair<string, JsonData> member in target.Properties) {
                if (!patch.TryGetProperty(member.Key, out JsonData change)) members.Add(member);
                else if (change.Kind != JsonDataKind.Null) members.Add(new KeyValuePair<string, JsonData>(member.Key, Merge(member.Value, change, done)));
            }
        }
        foreach (KeyValuePair<string, JsonData> change in patch.Properties) {
            if (change.Value.Kind == JsonDataKind.Null || (merging && target.TryGetProperty(change.Key, out _))) continue;
            members.Add(new KeyValuePair<string, JsonData>(change.Key, Merge(Nothing, change.Value, done)));
        }
        return done[pair] = JsonData.CreateObject(members, merging ? target.Location : patch.Location);
    }

    private static JsonData Difference(JsonData source, JsonData target, Dictionary<KeyValuePair<JsonData, JsonData>, JsonData> done) {
        if (target.Kind != JsonDataKind.Object) return target;
        var pair = new KeyValuePair<JsonData, JsonData>(source, target);
        if (done.TryGetValue(pair, out JsonData? known)) return known;
        var members = new List<KeyValuePair<string, JsonData>>();
        // Anything but an object is replaced by an empty one before the patch's members are added.
        bool merging = source.Kind == JsonDataKind.Object;
        if (merging) {
            foreach (KeyValuePair<string, JsonData> member in source.Properties) {
                if (!target.TryGetProperty(member.Key, out _)) members.Add(new KeyValuePair<string, JsonData>(member.Key, JsonData.CreateNull()));
            }
        }
        foreach (KeyValuePair<string, JsonData> member in target.Properties) {
            JsonData before = Nothing;
            if (merging && source.TryGetProperty(member.Key, out JsonData existing)) {
                if (JsonData.DeepEquals(existing, member.Value)) continue;
                before = existing;
            }
            if (member.Value.Kind == JsonDataKind.Null) {
                throw new ArgumentException("The member '" + member.Key + "' becomes null, which a merge patch cannot express; use JsonPatch.Create.", nameof(target));
            }
            // An object that takes the place of another kind of value needs no removals, so its members are the patch.
            members.Add(new KeyValuePair<string, JsonData>(member.Key, Difference(before, member.Value, done)));
        }
        return done[pair] = JsonData.CreateObject(members);
    }
}
