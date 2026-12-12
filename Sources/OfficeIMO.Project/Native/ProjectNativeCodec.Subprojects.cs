namespace OfficeIMO.Project;

internal static partial class ProjectNativeCodec {
    private static void ReadSubprojects(ProjectDocument document, ProjectNativeTable tasks,
        Dictionary<uint, ProjectNativeValue> properties, CancellationToken token) {
        try {
            int insertedRows = 0, externalRows = 0;
            foreach (var record in tasks.Records) {
                token.ThrowIfCancellationRequested();
                // Ordinary summary rows can also have the Rollup flag (0x0b400052). Only
                // the observed insertion pair distinguishes these two catalog rows.
                if (record.Boolean(0x0b400083) == true && record.Boolean(0x0b4000d3) == true) insertedRows++;
                if (record.Boolean(0x0b4000e8) == true) externalRows++;
            }
            if (insertedRows == 0 && externalRows == 0 && !ProjectNativeSchedulingProfile.HasSubprojects(properties)) return;
            if (properties.TryGetValue(ProjectNativeSchedulingProfile.SubprojectCount, out var count) && count.Length == 4 &&
                properties.TryGetValue(ProjectNativeSchedulingProfile.SubprojectTaskCount, out var external) &&
                external.Length == 4 && count.Int32() == insertedRows && external.Int32() == externalRows &&
                properties.TryGetValue(ProjectNativeSchedulingProfile.SubprojectData, out var catalog) &&
                (external.Int32() == 0 && TryReadInsertions(document, tasks, count.Int32(), catalog, token) ||
                 external.Int32() == 1 && count.Int32() == 0 && TryReadExternalPredecessor(document, tasks, catalog, token))) return;
        } catch (Exception ex) when (ex is InvalidDataException or System.Text.DecoderFallbackException) {
            // The optional catalog can be preserved without trusting its offsets.
        }
        document.NativeSource!.HasOpaqueSubprojects = true;
        Warn(document, "PROJECT_NATIVE_SUBPROJECT_CATALOG", "The inserted schedule references could not be decoded. Keep the native source.", "/Project/Subprojects");
    }

    // Project XML omits the native placeholder row. The dependency carries the
    // placeholder UID and a path ending in the remote display ID, not its UID.
    private static bool TryReadExternalPredecessor(ProjectDocument document, ProjectNativeTable tasks,
        ProjectNativeValue catalog, CancellationToken token) {
        if (catalog.Length > ushort.MaxValue || catalog.Int32() != catalog.Length || catalog.Int32(4) != 5 ||
            catalog.Int32(8) != 28 || catalog.Int32(12) != 0x00080020 || catalog.Int32(16) != 0x00180034 ||
            catalog.Int32(20) != 0x00200038 || catalog.UInt16(26) != 56 || catalog.Int32(28) != 1 ||
            catalog.Int32(48) != 0x00080008) return false;
        int uid = catalog.Int32(52), end = catalog.UInt16(24);
        if (uid <= 0 || end <= 56 || end >= catalog.Length ||
            !document.TaskIndex.TryGetValue(uid, out var placeholder) || placeholder.IsSummary || placeholder.Parent != null ||
            placeholder.DisplayId is not int position || position <= 0 ||
            document.Assignments.Any(a => a.Task == placeholder)) return false;
        string? path = InsertionName(catalog.Slice(56, end - 56));
        if (string.IsNullOrEmpty(path)) return false;
        int display = 0;
        foreach (var record in tasks.Records) {
            token.ThrowIfCancellationRequested();
            if (record.Boolean(0x0b4000e8) != true) continue;
            if (record.Uid != uid || record.Integer(0x0b4000ff) is not int id || id <= 0) return false;
            display = id;
        }
        if (display == 0 || document.Dependencies.Any(d => d.Successor == placeholder) ||
            !document.Dependencies.Any(d => d.Predecessor == placeholder)) return false;

        string reference = path + "\\" + display.ToString(System.Globalization.CultureInfo.InvariantCulture);
        foreach (var link in document.Dependencies) {
            token.ThrowIfCancellationRequested();
            if (link.Predecessor != placeholder) continue;
            document.DependencyPairs.Remove(ProjectDocument.PairKey(uid, link.Successor.Uid));
            link.Predecessor = null;
            link.CrossProject = true;
            link.CrossProjectName = reference;
        }
        document.NativeSource!.ExternalPredecessorUid = uid;
        document.Tasks.Items.Remove(placeholder);
        document.Retire(document.TaskIndex, uid);
        foreach (var task in document.AllTasks)
            if (task.DisplayId > position) task.DisplayId--;
        return true;
    }

    private static bool TryReadInsertions(ProjectDocument document, ProjectNativeTable tasks, int count,
        ProjectNativeValue catalog, CancellationToken token) {
        // One count field followed by four directory entries per inserted schedule.
        if (count < 1 || count > 1023 || count > tasks.Records.Count || catalog.Length > ushort.MaxValue ||
            catalog.Int32() != catalog.Length || catalog.Int32(4) != 1 + 4 * count ||
            catalog.Int32(8) != 12 + count * 16 || catalog.Int32(12 + count * 16) != count) return false;
        int next = 16 + count * 16;
        var links = new Dictionary<int, string>();
        for (int i = 0; i < count; i++) {
            token.ThrowIfCancellationRequested();
            int entry = 12 + i * 16;
            int id = catalog.UInt16(entry + 4), absolute = catalog.UInt16(entry + 8), relative = catalog.UInt16(entry + 12);
            int end = i + 1 == count ? catalog.Length : catalog.UInt16(entry + 16);
            if (catalog.UInt16(entry) != next || id != next + 20 || absolute != id + 8 ||
                absolute >= relative || relative >= end || end > catalog.Length ||
                catalog.UInt16(entry + 2) != 64 * i + 8 || catalog.UInt16(entry + 6) != 64 * i + 16 ||
                catalog.UInt16(entry + 10) != 64 * i + 32 || catalog.UInt16(entry + 14) != 64 * i + 56) return false;
            int uid = catalog.Int32(id);
            if (uid <= 0 || !document.TaskIndex.TryGetValue(uid, out var task) || !task.IsSummary || links.ContainsKey(uid)) return false;
            string? name = InsertionName(catalog.Slice(absolute, relative - absolute));
            if (string.IsNullOrEmpty(name)) return false;
            links.Add(uid, name!);
            next = end;
        }

        var decoded = new Dictionary<ProjectTask, ProjectSubprojectReference>();
        foreach (var record in tasks.Records) {
            token.ThrowIfCancellationRequested();
            if (!links.TryGetValue(record.Uid, out var name)) continue;
            if (record.Boolean(0x0b400083) != true || record.Boolean(0x0b4000d3) != true) return false;
            decoded.Add(document.TaskIndex[record.Uid], new ProjectSubprojectReference(name, record.Boolean(0x0b4000f6)));
        }
        if (decoded.Count != count) return false;
        foreach (var pair in decoded) pair.Key.Subproject = pair.Value;
        return true;
    }

    // Decode the Unicode portion of a serialized file moniker as inert text.
    // Never instantiate the moniker, normalize the path or access the target.
    private static string? InsertionName(ProjectNativeValue data) {
        if (data.Length < 56 || data.UInt32() != 0x303 || data.UInt32(4) != 0 ||
            data.UInt32(8) != 0xc0 || data.UInt32(12) != 0x46000000 || data.UInt16(16) != 0) return null;
        int ansi = data.Int32(18);
        if (ansi <= 0 || ansi > data.Length - 56 || data.Byte(21 + ansi) != 0) return null;
        int offset = 22 + ansi;
        int length = data.Length - offset - 34;
        if (data.UInt32(offset) != 0xdeadffff || data.Int32(offset + 24) != length + 6 ||
            data.Int32(offset + 28) != length || data.UInt16(offset + 32) != 3 || length <= 0) return null;
        string name = data.Slice(offset + 34, length).Unicode();
        return name.IndexOf('\0') < 0 ? name : null;
    }
}
