namespace OfficeIMO;

/// <summary>Controls how <see cref="OfficeFile"/> writes and publishes a file.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeFileWriteOptions {
    /// <summary>Default for <see cref="LockTimeout"/>: 2 seconds.</summary>
    public static TimeSpan DefaultLockTimeout => TimeSpan.FromSeconds(2);

    /// <summary>What to do when the destination exists. Default: <see cref="OfficeFileConflictPolicy.Replace"/>.</summary>
    public OfficeFileConflictPolicy FileConflict { get; set; }

    /// <summary>
    /// How long to wait for another program to close the destination before <see cref="OfficeFileInUseException"/> is thrown.
    /// <see cref="TimeSpan.Zero"/> doesn't wait, and <see cref="Timeout.InfiniteTimeSpan"/> waits until the call is canceled.
    /// Default: 2 seconds.
    /// </summary>
    /// <remarks>Only Windows stops a file that is open from being replaced; other systems never wait.</remarks>
    public TimeSpan LockTimeout { get; set; } = DefaultLockTimeout;

    /// <summary>
    /// Waits until the content is on the disk before the file is published, so a power failure can't leave an empty or cut-off file
    /// under the destination name. Turn it off for output that is easy to produce again, such as a large batch of exports.
    /// Default: <see langword="true"/>.
    /// </summary>
    public bool FlushToDisk { get; set; } = true;

    /// <summary>
    /// Gives access only to the account that writes the file, plus SYSTEM and administrators on Windows. The content is never
    /// readable by others, not even while it is being written. When off, a replaced file keeps its permissions and a new file gets
    /// the folder's. The write fails on a file system without permissions, such as FAT. Default: <see langword="false"/>.
    /// </summary>
    public bool OwnerOnly { get; set; }

    /// <summary>Creates an independent copy of these options.</summary>
    public OfficeFileWriteOptions Clone() => (OfficeFileWriteOptions)MemberwiseClone();
}
