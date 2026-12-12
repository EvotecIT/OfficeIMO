namespace OfficeIMO.Project;

internal sealed partial class ProjectNativeWriter {
    // Appending an unassigned resource and its derived calendar neither reindexes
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
        var resource = _document.Resources.Last();
        var calendar = resource.Calendar;
        if (resource.Uid <= 0 || resource.Type != ProjectResourceType.Work || resource.IsNull != false ||
            string.IsNullOrWhiteSpace(resource.Name) || calendar == null || calendar.BaseCalendar != _document.Calendar ||
            _document.Calendar == null || calendar.IsBaseCalendar != false || calendar.Uid <= 0 ||
            _document.Assignments.Any(a => a.Resource == resource) ||
            _document.Resources.Any(r => r != resource && r.Uid >= resource.Uid) ||
            _document.Calendars.Any(c => c != calendar && c.Uid >= calendar.Uid)) return false;
        string person = Path(resource, "Resource"), derived = Path(calendar, "Calendar");
        if (_original.ContainsKey(person + "/Uid") || _original.ContainsKey(derived + "/Uid") ||
            !_changes.All(key => (Group(key) == person && key.Substring(person.Length) is
                "/Uid" or "/Name" or "/Calendar" or "/Type" or "/DisplayId" or "/IsNull" or "/StandardRate" or "/MaxUnits") ||
                (Group(key) == derived && key.Substring(derived.Length) is "/Uid" or "/Name" or "/IsBaseCalendar" or "/BaseCalendar")))
            return false;

        return OnlyTableSizesChanged() && OriginalTableRowsUnchanged();
    }

    private bool OnlyTableSizesChanged() {
        if (!_replacements.TryGetValue(_profile.Properties, out var output)) return false;
        var expected = (byte[])_file.Streams[_profile.Properties].Clone();
        foreach (var table in new[] { (Name: "Rsc", Id: 2u), (Name: "Cal", Id: 3u) }) {
            string prefix = _profile.DataRoot + "/TBknd" + table.Name + "/";
            if (!_properties.TryGetValue(0x01000000u | table.Id, out var count) || count.Length != 4 ||
                !_properties.TryGetValue(0x00010000u | table.Id, out var size) || size.Length != 4 ||
                !_properties.TryGetValue(0x00800000u | table.Id, out var deleted) || deleted.Length != 4 || deleted.Int32() != 0 ||
                !_replacements.TryGetValue(prefix + "Var2Data", out var data) ||
                !_replacements.TryGetValue(prefix + "FixedMeta", out var meta) || meta.Length < 16 ||
                BitConverter.ToInt32(meta, 8) != count.Int32() + 1) return false;
            Put(expected, count.Offset, count.Int32() + 1);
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
            string name = stream.Key.Substring(stream.Key.LastIndexOf('/') + 1);
            bool fixedMeta = name is "FixedMeta" or "Fixed2Meta";
            bool variableMeta = name == "VarMeta";
            if (bytes.Length <= original.Length || !fixedMeta && !variableMeta && name is not ("FixedData" or "Fixed2Data" or "Var2Data")) return false;
            for (int i = 0; i < original.Length; i++) {
                if ((i & 65535) == 0) _token.ThrowIfCancellationRequested();
                if (fixedMeta && i >= 8 && i < 16 || variableMeta && (i >= 8 && i < 12 || i >= 20 && i < 24)) continue;
                if (original[i] != bytes[i]) return false;
            }
        }
        return true;
    }
}
