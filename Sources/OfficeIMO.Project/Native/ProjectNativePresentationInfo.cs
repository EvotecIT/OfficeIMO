using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Project;

/// <summary>A named MPP14 presentation record. Its layout and expressions remain opaque.</summary>
public sealed class ProjectNativePresentationInfo {
    private const int MaxRecords = 4096;
    private static readonly UnicodeEncoding Unicode = new(false, false, true);

    private ProjectNativePresentationInfo(ProjectPresentationKind kind, int id, string name) {
        Kind = kind;
        Id = id;
        Name = name;
    }

    /// <summary>Presentation storage family.</summary>
    public ProjectPresentationKind Kind { get; }
    /// <summary>Stored identifier local to this family.</summary>
    public int Id { get; }
    /// <summary>Stored label including any menu accelerator markers.</summary>
    public string Name { get; }

    internal static IReadOnlyList<ProjectNativePresentationInfo> Read(ProjectNativeInfo info, OfficeCompoundFile file,
        OfficeCompoundFileReader.ReadSession? session, CancellationToken token) {
        if (info.Profile.Version != 14) return Array.Empty<ProjectNativePresentationInfo>();
        var result = new List<ProjectNativePresentationInfo>();
        foreach (var meta in info.Streams) {
            token.ThrowIfCancellationRequested();
            if (meta.Presentation is not (ProjectPresentationKind.View or ProjectPresentationKind.Table or
                ProjectPresentationKind.Group or ProjectPresentationKind.Filter) ||
                !meta.Path.EndsWith("/FixedMeta", StringComparison.Ordinal) || meta.Path.Split('/').Length != 3 ||
                meta.Length <= 16 || meta.Length > 16 + MaxRecords * 10 || (meta.Length - 16) % 10 != 0) continue;
            int width = meta.Presentation == ProjectPresentationKind.View ? 138 : 230;
            int count = (meta.Length - 16) / 10;
            string dataPath = meta.Path.Substring(0, meta.Path.Length - 9) + "FixedData";
            var data = info.Streams.FirstOrDefault(s => s.Path == dataPath);
            if (data == null || data.Length != count * width) continue;
            var index = Bytes(meta);
            if (BitConverter.ToUInt32(index, 0) != 0xfadfadba || BitConverter.ToInt32(index, 4) != 4 ||
                BitConverter.ToInt32(index, 8) != count || BitConverter.ToInt32(index, 12) != data.Length) continue;
            var rows = Bytes(data);
            int start = result.Count;
            var ids = new HashSet<int>();
            for (int i = 0; i < count; i++) {
                token.ThrowIfCancellationRequested();
                int offset = i * width;
                int id = BitConverter.ToInt32(rows, offset);
                if (BitConverter.ToInt32(index, 20 + i * 10) != offset || id <= 0 || !ids.Add(id)) break;
                int length = 0;
                while (length < 104 && BitConverter.ToUInt16(rows, offset + 4 + length) != 0) length += 2;
                if (length == 0 || length == 104) break;
                try {
                    result.Add(new ProjectNativePresentationInfo(meta.Presentation.Value, id,
                        Unicode.GetString(rows, offset + 4, length)));
                } catch (DecoderFallbackException) { break; }
            }
            // A partial list would make remaining references look unoccupied.
            if (result.Count - start != count) result.RemoveRange(start, result.Count - start);
        }
        return result.AsReadOnly();

        byte[] Bytes(ProjectNativeStreamInfo stream) {
            if (session == null) return file.Streams[stream.Path];
            using var input = session.OpenStream(stream.Path);
            return OfficeStreamReader.ReadAllBytes(input, token, stream.Length);
        }
    }
}
