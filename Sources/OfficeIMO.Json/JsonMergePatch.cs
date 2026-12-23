namespace OfficeIMO.Json;

/// <summary>
/// JSON Merge Patch (RFC 7396): a patch shaped like the document it changes. Its members replace or add members,
/// <c>null</c> removes one, nested objects merge, and arrays are replaced whole.
/// </summary>
public static class JsonMergePatch {
    /// <summary>Applies a merge patch and returns the result; the target stays as it is.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="target"/> or <paramref name="patch"/> is null.</exception>
    public static JsonData Apply(JsonData target, JsonData patch) {
        if (target is null) throw new ArgumentNullException(nameof(target));
        if (patch is null) throw new ArgumentNullException(nameof(patch));
        return Merge(target, patch);
    }

    /// <summary>Builds the merge patch that turns <paramref name="source"/> into <paramref name="target"/>.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> or <paramref name="target"/> is null.</exception>
    /// <exception cref="ArgumentException">
    /// The target gives an object member the value null, which a merge patch can only remove. <see cref="JsonPatch"/> can set it.
    /// </exception>
    public static JsonData Create(JsonData source, JsonData target) {
        if (source is null) throw new ArgumentNullException(nameof(source));
        if (target is null) throw new ArgumentNullException(nameof(target));
        return Difference(source, target);
    }

    private static JsonData Merge(JsonData? target, JsonData patch) {
        if (patch.Kind != JsonDataKind.Object) return patch;
        var members = new List<KeyValuePair<string, JsonData>>();
        bool merging = target is not null && target.Kind == JsonDataKind.Object;
        if (merging) {
            foreach (KeyValuePair<string, JsonData> member in target!.Properties) {
                if (!patch.TryGetProperty(member.Key, out JsonData change)) members.Add(member);
                else if (change.Kind != JsonDataKind.Null) members.Add(new KeyValuePair<string, JsonData>(member.Key, Merge(member.Value, change)));
            }
        }
        foreach (KeyValuePair<string, JsonData> change in patch.Properties) {
            if (change.Value.Kind == JsonDataKind.Null || (merging && target!.TryGetProperty(change.Key, out _))) continue;
            members.Add(new KeyValuePair<string, JsonData>(change.Key, Merge(null, change.Value)));
        }
        return JsonData.CreateObject(members, merging ? target!.Location : patch.Location);
    }

    private static JsonData Difference(JsonData? source, JsonData target) {
        if (target.Kind != JsonDataKind.Object) return target;
        var members = new List<KeyValuePair<string, JsonData>>();
        // Anything but an object is replaced by an empty one before the patch's members are added.
        bool merging = source is not null && source.Kind == JsonDataKind.Object;
        if (merging) {
            foreach (KeyValuePair<string, JsonData> member in source!.Properties) {
                if (!target.TryGetProperty(member.Key, out _)) members.Add(new KeyValuePair<string, JsonData>(member.Key, JsonData.CreateNull()));
            }
        }
        foreach (KeyValuePair<string, JsonData> member in target.Properties) {
            JsonData? before = null;
            if (merging && source!.TryGetProperty(member.Key, out JsonData existing)) {
                if (JsonData.DeepEquals(existing, member.Value)) continue;
                before = existing;
            }
            if (member.Value.Kind == JsonDataKind.Null) {
                throw new ArgumentException("The member '" + member.Key + "' becomes null, which a merge patch cannot express; use JsonPatch.Create.", nameof(target));
            }
            // An object that takes the place of another kind of value needs no removals, so its members are the patch.
            members.Add(new KeyValuePair<string, JsonData>(member.Key, Difference(before, member.Value)));
        }
        return JsonData.CreateObject(members);
    }
}
