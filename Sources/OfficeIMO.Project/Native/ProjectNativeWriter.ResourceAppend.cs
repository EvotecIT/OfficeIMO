namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    // Appending unassigned resources with separate derived calendars neither reindexes
    // existing rows nor changes the inputs to any existing assignment. Qualify
    // the actual staged bytes as well as the model delta before reporting that.
    private bool IsPreservingResourceAppend() {
        var source = _document.NativeSource!;
        if (_profile != ProjectNativeProfile.Mpp14 || source.Info.IsTemplate || _options.Format != ProjectFileFormat.Mpp14 ||
            source.Info.ProducerVersion is not ("16,0,20625,20206" or "16,0,20326,20144") || source.Info.HasEmbeddedContent || source.Info.HasSignatureStorage ||
            source.Info.Streams.Any(s => s.Content != ProjectNativeContent.None) ||
            ProjectNativeSchedulingProfile.HasSubprojects(_properties) || source.HasOpaqueSubprojects ||
            !_properties.TryGetValue(0x02401390, out var fields) || fields.Length != 8 || fields.Int32() != 8 ||
            fields.Int32(4) != 0 || _document.Resources.Count == 0) return false;
        if (_document.Calendar == null) return false;
        int lastResource = 0, lastCalendar = 0;
        var resources = new HashSet<string>(StringComparer.Ordinal);
        var calendars = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in _document.Calendars) {
            _token.ThrowIfCancellationRequested();
            string path = Path(item, "Calendar");
            if (_original.ContainsKey(path + "/Uid")) {
                if (calendars.Count != 0) return false;
            } else if (item.Uid <= lastCalendar || item.IsBaseCalendar != false || item.BaseCalendar != _document.Calendar ||
                !calendars.Add(path)) return false;
            lastCalendar = Math.Max(lastCalendar, item.Uid);
        }
        if (calendars.Count == 0) return false;

        var paired = new HashSet<ProjectCalendar>();
        foreach (var resource in _document.Resources) {
            _token.ThrowIfCancellationRequested();
            string path = Path(resource, "Resource");
            if (_original.ContainsKey(path + "/Uid")) {
                if (resources.Count != 0) return false;
            } else if (resource.Uid <= lastResource || resource.Type != ProjectResourceType.Work || resource.IsNull != false ||
                string.IsNullOrWhiteSpace(resource.Name) || resource.Calendar == null ||
                !calendars.Contains(Path(resource.Calendar, "Calendar")) || !paired.Add(resource.Calendar) ||
                !resources.Add(path)) return false;
            lastResource = Math.Max(lastResource, resource.Uid);
        }
        if (resources.Count != calendars.Count) return false;
        foreach (var assignment in _document.Assignments) {
            _token.ThrowIfCancellationRequested();
            if (assignment.Resource != null && resources.Contains(Path(assignment.Resource, "Resource"))) return false;
        }

        foreach (var key in _changes) {
            _token.ThrowIfCancellationRequested();
            string group = Group(key);
            string field = key.Substring(group.Length);
            if (resources.Contains(group) && field is "/Uid" or "/Name" or "/Calendar" or "/Type" or "/DisplayId" or
                "/IsNull" or "/StandardRate" or "/MaxUnits") continue;
            if (calendars.Contains(group) && field is "/Uid" or "/Name" or "/IsBaseCalendar" or "/BaseCalendar") continue;
            return false;
        }
        return OnlyTableSizesChanged(resources.Count) && OriginalTableRowsUnchanged();
    }

    private bool OnlyTableSizesChanged(int added) {
        if (!_replacements.TryGetValue(_profile.Properties, out var output)) return false;
        var expected = (byte[])_file.Streams[_profile.Properties].Clone();
        foreach (var table in new[] { (Name: "Rsc", Id: 2u), (Name: "Cal", Id: 3u) }) {
            string prefix = _profile.DataRoot + "/TBknd" + table.Name + "/";
            if (!_properties.TryGetValue(0x01000000u | table.Id, out var count) || count.Length != 4 || count.Int32() < 0 || count.Int32() > int.MaxValue - added ||
                !_properties.TryGetValue(0x00010000u | table.Id, out var size) || size.Length != 4 ||
                !_properties.TryGetValue(0x00800000u | table.Id, out var deleted) || deleted.Length != 4 || deleted.Int32() != 0 ||
                !_replacements.TryGetValue(prefix + "Var2Data", out var data) ||
                !_replacements.TryGetValue(prefix + "FixedMeta", out var meta) || meta.Length < 16 ||
                BitConverter.ToInt32(meta, 8) != count.Int32() + added) return false;
            Put(expected, count.Offset, count.Int32() + added);
            Put(expected, size.Offset, data.Length);
        }
        return expected.SequenceEqual(output);
    }

    private bool OriginalTableRowsUnchanged() {
        foreach (var stream in _replacements) {
            if (stream.Key == _profile.Properties) continue;
            if (!_file.Streams.TryGetValue(stream.Key, out var original)) return false;
            var bytes = stream.Value;
            _token.ThrowIfCancellationRequested();
            if (original.Length == bytes.Length && original.SequenceEqual(bytes)) continue;
            if (!stream.Key.StartsWith(_profile.DataRoot + "/TBkndRsc/", StringComparison.Ordinal) &&
                !stream.Key.StartsWith(_profile.DataRoot + "/TBkndCal/", StringComparison.Ordinal)) return false;
            if (!PreservesTablePrefix(stream.Key, original, bytes)) return false;
        }
        return true;
    }

    private bool PreservesTablePrefix(string key, byte[] original, byte[] bytes) {
        string name = key.Substring(key.LastIndexOf('/') + 1);
        bool fixedMeta = name is "FixedMeta" or "Fixed2Meta";
        bool variableMeta = name == "VarMeta";
        if (bytes.Length <= original.Length || !fixedMeta && !variableMeta && name is not ("FixedData" or "Fixed2Data" or "Var2Data")) return false;
        for (int i = 0; i < original.Length; i++) {
            if ((i & 65535) == 0) _token.ThrowIfCancellationRequested();
            if (fixedMeta && i >= 8 && i < 16 || variableMeta && (i >= 8 && i < 12 || i >= 20 && i < 24)) continue;
            if (original[i] != bytes[i]) return false;
        }
        return true;
    }
}
