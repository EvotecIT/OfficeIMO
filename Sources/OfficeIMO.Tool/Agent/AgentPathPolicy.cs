namespace OfficeIMO.Tool.Agent;

internal sealed class AgentPathPolicy {
    internal const string AllowedRootsEnvironmentVariable = "OFFICEIMO_MCP_ALLOWED_ROOTS";
    private readonly IReadOnlyList<string> _allowedRoots;

    internal AgentPathPolicy(IEnumerable<string>? allowedRoots = null) {
        _allowedRoots = (allowedRoots ?? Array.Empty<string>())
            .Where(static root => !string.IsNullOrWhiteSpace(root))
            .Select(OfficeImoToolPathSafety.ResolveExistingLinks)
            .Distinct(StringComparer.Ordinal)
            .ToArray();
    }

    internal static AgentPathPolicy FromEnvironment() {
        string? configured = Environment.GetEnvironmentVariable(AllowedRootsEnvironmentVariable);
        return string.IsNullOrWhiteSpace(configured)
            ? new AgentPathPolicy()
            : FromConfiguredRoots(configured);
    }

    internal static AgentPathPolicy FromMcpEnvironment() =>
        ForMcp(Environment.GetEnvironmentVariable(AllowedRootsEnvironmentVariable));

    internal static AgentPathPolicy ForMcp(string? configuredRoots) {
        if (string.IsNullOrWhiteSpace(configuredRoots)) {
            throw new AgentUsageException(
                AllowedRootsEnvironmentVariable + " must name at least one authorized directory before the MCP server starts.");
        }
        return FromConfiguredRoots(configuredRoots);
    }

    internal string ResolveInput(string path) {
        if (string.IsNullOrWhiteSpace(path)) throw new AgentUsageException("An input path is required.");
        string resolved = OfficeImoToolPathSafety.ResolveExistingLinks(path);
        if (!File.Exists(resolved) && !Directory.Exists(resolved)) {
            throw new FileNotFoundException("Input path '" + resolved + "' does not exist.", resolved);
        }
        EnsureAllowed(resolved);
        // A local Outlook Express catalog names other files in its own directory.
        if (!Directory.Exists(resolved) &&
            string.Equals(Path.GetFileName(resolved), "Folders.dbx", StringComparison.OrdinalIgnoreCase)) {
            EnsureAllowed(Path.GetDirectoryName(resolved)!);
        }
        return resolved;
    }

    /// <summary>Opens an input file and checks the opened file against the allowed folders, also when the path changed after <see cref="ResolveInput"/>.</summary>
    /// <param name="path">The file to open.</param>
    /// <param name="maxInputBytes">Refuses a larger file. The opened file is measured, because the path can name another one by now.</param>
    /// <param name="share">What other programs may do with the file while it is open.</param>
    internal FileStream OpenInput(string path, long maxInputBytes = long.MaxValue, FileShare share = FileShare.Read) {
        FileStream stream = OfficeImoToolPathSafety.OpenRegularFileForRead(ResolveInput(path), followLinks: true, _allowedRoots, share);
        if (stream.Length <= maxInputBytes) return stream;
        stream.Dispose();
        throw new AgentUsageException("The input exceeds maxInputBytes.");
    }

    /// <summary>Opens an input for an engine that reads a file by its path.</summary>
    internal FileStream OpenFile(string path) => OpenInput(path);

    /// <summary>Opens an input that another program, such as Word or OneNote, may have open for writing.</summary>
    internal FileStream OpenSharedFile(string path) => OpenInput(path, share: FileShare.ReadWrite | FileShare.Delete);

    /// <summary>Opens a mail store, or an address book, which Outlook may be updating.</summary>
    internal FileStream OpenMailFile(string path) =>
        string.Equals(Path.GetExtension(path), ".oab", StringComparison.OrdinalIgnoreCase) ? OpenSharedFile(path) : OpenFile(path);

    internal string ResolveOutput(string path) {
        if (string.IsNullOrWhiteSpace(path)) throw new AgentUsageException("An output path is required.");
        string resolved = OfficeImoToolPathSafety.ResolveExistingLinks(path);
        EnsureAllowed(resolved);
        return resolved;
    }

    private void EnsureAllowed(string path) {
        if (_allowedRoots.Count == 0) return;
        if (_allowedRoots.Any(root => IsSameOrChildPathExact(root, path))) return;
        throw new UnauthorizedAccessException(
            "Path is outside the configured OfficeIMO MCP roots. Configure " +
            AllowedRootsEnvironmentVariable + " to allow it.");
    }

    private static AgentPathPolicy FromConfiguredRoots(string configuredRoots) {
        string[] roots = configuredRoots.Split(
            Path.PathSeparator,
            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (roots.Length == 0) {
            throw new AgentUsageException(
                AllowedRootsEnvironmentVariable +
                " must contain at least one directory when it is configured.");
        }
        return new AgentPathPolicy(roots);
    }

    private static bool IsSameOrChildPathExact(string parentPath, string candidatePath) {
        if (string.Equals(parentPath, candidatePath, StringComparison.Ordinal)) return true;
        string parentPrefix = Path.EndsInDirectorySeparator(parentPath)
            ? parentPath
            : parentPath + Path.DirectorySeparatorChar;
        return candidatePath.StartsWith(parentPrefix, StringComparison.Ordinal);
    }
}

internal sealed class AgentUsageException : Exception {
    internal AgentUsageException(string message) : base(message) { }
    internal AgentUsageException(string message, Exception innerException) : base(message, innerException) { }
}
