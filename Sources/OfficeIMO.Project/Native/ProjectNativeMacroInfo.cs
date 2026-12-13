using OfficeIMO.Core.Internal;

namespace OfficeIMO.Project;

/// <summary>Declarations from a native VBA directory. No module source, compiled code or referenced libraries are loaded by the inspector.</summary>
public sealed class ProjectNativeMacroInfo {
    internal const int MaximumBytes = 512 * 1024;
    private const int MaximumDirectories = 8;

    private ProjectNativeMacroInfo(string path, OfficeVbaInspection inspection) {
        DirectoryPath = path;
        Name = inspection.Name;
        CodePage = inspection.CodePage;
        ModuleNames = Array.AsReadOnly(inspection.Modules.Select(m => m.Name).ToArray());
        Limitation = inspection.Limitation;
    }

    /// <summary>Full path to the directory stream, including any enclosing object storage.</summary>
    public string DirectoryPath { get; }
    /// <summary>Declared project name when readable.</summary>
    public string? Name { get; }
    /// <summary>Declared project code page when readable.</summary>
    public int? CodePage { get; }
    /// <summary>Declared module names. Presence does not establish that the module streams are valid.</summary>
    public IReadOnlyList<string> ModuleNames { get; }
    /// <summary>Reason directory metadata could not be decoded, if any.</summary>
    public string? Limitation { get; }

    internal static IReadOnlyList<ProjectNativeMacroInfo> Read(OfficeCompoundFile file,
        OfficeCompoundFileReader.ReadSession? session, CancellationToken token) {
        var results = new List<ProjectNativeMacroInfo>();
        foreach (var entry in file.Entries) {
            if (!entry.IsStream || entry.IsFallback || !(entry.Path.Equals("VBA/dir", StringComparison.OrdinalIgnoreCase)
                || entry.Path.EndsWith("/VBA/dir", StringComparison.OrdinalIgnoreCase))) continue;
            token.ThrowIfCancellationRequested();
            OfficeVbaInspection inspection;
            if (results.Count >= MaximumDirectories || entry.Size > MaximumBytes) {
                inspection = new OfficeVbaInspection("The directory exceeds the VBA inspection size or count limit.");
            } else {
                byte[] bytes;
                if (session == null) bytes = file.Streams[entry.Path];
                else {
                    using var stream = session.OpenStream(entry.Path);
                    bytes = OfficeStreamReader.ReadAllBytes(stream, token, MaximumBytes);
                }
                inspection = OfficeVbaProjectInspector.Inspect(new Dictionary<string, byte[]> { ["VBA/dir"] = bytes },
                    MaximumBytes, token);
            }
            results.Add(new ProjectNativeMacroInfo(entry.Path, inspection));
        }
        return results.AsReadOnly();
    }
}
