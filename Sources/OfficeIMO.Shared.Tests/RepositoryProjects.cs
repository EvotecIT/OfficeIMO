namespace OfficeIMO.Shared.Tests;

/// <summary>Finds the project files of this checkout.</summary>
internal static class RepositoryProjects {
    /// <summary>Leaves out build output and other checkouts below the root, such as linked worktrees, which hold a <c>.git</c> entry of their own.</summary>
    internal static IEnumerable<string> Enumerate(string root) {
        foreach (string project in Directory.EnumerateFiles(root, "*.csproj")) yield return project;
        foreach (string directory in Directory.EnumerateDirectories(root)) {
            if (Path.GetFileName(directory).ToLowerInvariant() is "bin" or "obj" or ".git" or "node_modules") continue;
            string git = Path.Combine(directory, ".git");
            if (File.Exists(git) || Directory.Exists(git)) continue;
            foreach (string project in Enumerate(directory)) yield return project;
        }
    }
}
