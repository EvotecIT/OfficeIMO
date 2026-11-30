using System.ComponentModel;

namespace OfficeIMO;

/// <summary>A file was published successfully and removing its staging name failed.</summary>
public sealed class OfficeFilePublicationCleanupException : IOException {
    internal OfficeFilePublicationCleanupException(string destinationPath, string stagingPath, int nativeErrorCode)
        : base($"Published '{destinationPath}'. Removing the staging file '{stagingPath}' failed (OS error {nativeErrorCode}).",
            new Win32Exception(nativeErrorCode)) {
        DestinationPath = destinationPath;
        StagingPath = stagingPath;
    }

    /// <summary>The path where the completed file was published.</summary>
    public string DestinationPath { get; }

    /// <summary>The staging path that could not be removed. It may still refer to the published file.</summary>
    public string StagingPath { get; }
}
