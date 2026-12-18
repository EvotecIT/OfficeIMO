using OfficeIMO.Internal;
using OfficeIMO.Project;

namespace OfficeIMO.Studio.Features.Workflows;

internal sealed record StudioProjectTask(int Uid, string Name, DateTime? StoredStart, DateTime? StoredFinish, bool Summary);

/// <summary>Captured Project input shared by native and desktop hosts. Publication belongs to the host.</summary>
internal sealed record StudioProjectSnapshot(byte[] Bytes, string FileName, ProjectInspection Info, StudioProjectTask[] Tasks, string Notices) {
    internal string Extension => Info.DefaultSaveFormat switch {
        ProjectFileFormat.Xml => ".xml",
        ProjectFileFormat.Mpx4 => ".mpx",
        ProjectFileFormat.Mpt8 or ProjectFileFormat.Mpt9 or ProjectFileFormat.Mpt12 or ProjectFileFormat.Mpt14 => ".mpt",
        ProjectFileFormat.Mpp8 or ProjectFileFormat.Mpp9 or ProjectFileFormat.Mpp12 or ProjectFileFormat.Mpp14 => ".mpp",
        _ => throw new InvalidDataException("Unknown Project format.")
    };

    internal static bool ValidName(string name) =>
        !string.IsNullOrWhiteSpace(name) && name.Length <= 255 && !name.Any(char.IsControl);

    internal static StudioProjectSnapshot Inspect(byte[] bytes, string name, CancellationToken token) {
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.SourceName = name;
        using var buffer = new MemoryStream(bytes, false);
        using var plan = ProjectDocument.Load(buffer, limits, token);
        var info = plan.Inspect(token);
        var rows = new List<StudioProjectTask>(info.TaskCount);
        foreach (var task in plan.AllTasks) {
            token.ThrowIfCancellationRequested();
            if (task.Uid <= 0 || task.IsNull == true) continue;
            rows.Add(new(task.Uid, task.Name ?? "", task.Start,
                task.Finish, task.IsSummary));
        }
        return new(bytes, name, info, rows.ToArray(), Findings(info.ReadDiagnostics.Concat(plan.Validate(token).Diagnostics)));
    }

    private static string Findings(IEnumerable<OfficeDiagnostic> diagnostics) => string.Join(Environment.NewLine,
        diagnostics.Take(100).Select(d => $"{d.Code}  {d.Location}  {d.Message}"));

    internal StudioProjectSnapshot Rename(int uid, string name, string failureMessage, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (uid <= 0 || !ValidName(name) || !Tasks.Any(t => t.Uid == uid)) throw new ArgumentException(failureMessage);
        name = name.Trim();
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.SourceName = FileName;
        limits.AccessMode = OfficeDocumentAccessMode.ReadWrite;
        using var input = new MemoryStream(Bytes, false);
        using var plan = ProjectDocument.Load(input, limits, token);
        plan.Tasks.GetByUid(uid).Name = name;
        var options = new ProjectSaveOptions { Format = Info.DefaultSaveFormat, MaxOutputBytes = limits.MaxInputBytes };
        var report = plan.AssessSave(options, token);
        if (report.HasErrors || report.HasLoss) throw new InvalidDataException(Findings(report.Diagnostics));
        using var output = new MemoryStream();
        plan.Save(output, options, token);
        var result = Inspect(output.ToArray(), FileName, token);
        if (result.Info.DefaultSaveFormat != options.Format || result.Info.ResourceCount != Info.ResourceCount ||
            result.Info.AssignmentCount != Info.AssignmentCount || result.Info.DependencyCount != Info.DependencyCount ||
            !Tasks.Select(t => t.Uid == uid ? t with { Name = name } : t).SequenceEqual(result.Tasks))
            throw new InvalidDataException(failureMessage);
        return result;
    }
}
