using System.Runtime.InteropServices;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeTrueTypeFont {
    private const string AppleSystemFonts = "/System/Library/Fonts";
    private static readonly bool IsIos = RuntimeInformation.IsOSPlatform(OSPlatform.Create("IOS"));

    /// <summary>Standard host locations, including the fonts shipped with installed Office apps on macOS.</summary>
    private static IEnumerable<string> CandidateFontDirectories(CancellationToken cancellationToken) {
        string windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
        if (!string.IsNullOrEmpty(windows)) yield return Path.Combine(windows, "Fonts");
        // Office's bundled copy of a family wins over macOS's own top-level copy (Symbol, the
        // only such family), not over Supplemental, whose Arial and Times New Roman Office uses.
        yield return "/System/Library/Fonts/Supplemental";
        foreach (string directory in OfficeInstalledApplicationFonts.GetDirectories()) yield return directory;
        yield return AppleSystemFonts;
        // iOS keeps its fonts in folders such as Core and WebFonts, with none at the top level.
        if (IsIos) {
            foreach (string directory in EnumerateUserFontDirectories(AppleSystemFonts, cancellationToken).Skip(1))
                yield return directory;
        }
        yield return "/Library/Fonts";
        string home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        if (RuntimeInformation.IsOSPlatform(OSPlatform.OSX) && !string.IsNullOrEmpty(home)) {
            foreach (string directory in EnumerateUserFontDirectories(Path.Combine(home, "Library", "Fonts"), cancellationToken))
                yield return directory;
        }
        yield return "/usr/share/fonts/truetype/dejavu";
        yield return "/usr/share/fonts/truetype/liberation2";
        yield return "/usr/share/fonts/truetype/liberation";
        yield return "/usr/share/fonts/dejavu";
        yield return "/usr/share/fonts/liberation";
        yield return "/usr/share/fonts/truetype/crosextra";
        yield return "/usr/share/fonts/truetype/carlito";
        yield return "/usr/share/fonts/truetype/caladea";
        yield return "/usr/share/fonts/truetype/inter";
        if (!string.IsNullOrEmpty(home)) {
            foreach (string root in new[] { Path.Combine(home, ".fonts"), Path.Combine(home, ".local", "share", "fonts") })
                foreach (string directory in EnumerateUserFontDirectories(root, cancellationToken)) yield return directory;
        }
    }

    /// <summary>The plain sans-serif files under a font root with nested folders, in order of preference.</summary>
    internal static IEnumerable<string> NestedDefaultFontPaths(string root) {
        string[] files = EnumerateUserFontDirectories(root).SelectMany(SafeEnumerateFontFiles).ToArray();
        foreach (string key in new[] { "arial", "helvetica", "helveticaneue", "sfui" }) {
            foreach (string file in files) {
                if (NormalizeFontFamilyKey(Path.GetFileNameWithoutExtension(file)) == key) yield return file;
            }
        }
    }

    private static IEnumerable<string> SafeEnumerateFontFiles(string directory) {
        foreach (string file in OfficeCloudFontFiles.EnumerateChildren(directory, directories: false, maximum: 8192)) {
            string extension = Path.GetExtension(file);
            if (string.Equals(extension, ".ttf", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(extension, ".otf", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(extension, ".ttc", StringComparison.OrdinalIgnoreCase)) yield return file;
        }
    }

    /// <summary>Includes conventional nested user font folders without following links or scanning an unbounded tree.</summary>
    internal static IEnumerable<string> EnumerateUserFontDirectories(string root, CancellationToken cancellationToken = default) {
        const int MaximumDirectories = 512;
        const int MaxDepth = 8;
        var pending = new Queue<(string Path, int Depth)>();
        pending.Enqueue((root, 0));
        int discovered = 1;
        while (pending.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var current = pending.Dequeue();
            yield return current.Path;
            if (current.Depth >= MaxDepth || discovered >= MaximumDirectories) continue;
            foreach (string child in OfficeCloudFontFiles.EnumerateChildren(current.Path, directories: true,
                maximum: MaximumDirectories)) {
                cancellationToken.ThrowIfCancellationRequested();
                pending.Enqueue((child, current.Depth + 1));
                if (++discovered >= MaximumDirectories) break;
            }
        }
    }
}
