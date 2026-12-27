using System.Diagnostics;
using System.Runtime.InteropServices;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeFileCommit {
        /// <summary>What a commit may do besides putting the staged file in place.</summary>
        internal struct CommitSettings {
            internal ConflictPolicy ConflictPolicy;
            /// <summary>Moves the destination aside when the file system has no atomic replacement.</summary>
            internal bool AllowBackupFallback;
            internal bool AllowReadOnlyUnixDestination;
            /// <summary>Publishes with mode 0600 on Unix. On Windows a replaced file keeps its access list.</summary>
            internal bool OwnerOnlyUnixPermissions;
            /// <summary>Publishes with owner-only access on every system, also over a file that others could read.</summary>
            internal bool OwnerOnly;
            /// <summary>How long another program may hold the destination open. Null uses the default.</summary>
            internal TimeSpan? LockTimeout;
        }

        /// <summary>Publishes a staged file, waiting while another program holds the destination open.</summary>
        internal static void Commit(string temporaryPath, string targetPath, CommitSettings settings,
            CancellationToken cancellationToken = default) {
            var commit = new PendingCommit(temporaryPath, targetPath, settings);
            while (commit.TryPublish() is { } delay) {
                if (cancellationToken.WaitHandle.WaitOne(delay)) cancellationToken.ThrowIfCancellationRequested();
            }
        }

        /// <summary>As <see cref="Commit"/>, without holding a thread while it waits.</summary>
        internal static async Task CommitAsync(string temporaryPath, string targetPath, CommitSettings settings,
            CancellationToken cancellationToken = default) {
            var commit = new PendingCommit(temporaryPath, targetPath, settings);
            while (commit.TryPublish() is { } delay) await Task.Delay(delay, cancellationToken).ConfigureAwait(false);
        }

        private sealed class PendingCommit {
            private readonly string _temporaryPath;
            private readonly string _targetPath;
            private readonly CommitSettings _settings;
            private readonly TimeSpan _lockTimeout;
            private readonly Stopwatch _elapsed = new();
            private int _delay = 10;

            internal PendingCommit(string temporaryPath, string targetPath, CommitSettings settings) {
                ArgumentException.ThrowIfNullOrWhiteSpace(temporaryPath);
                _temporaryPath = temporaryPath;
                _targetPath = GetFullTargetPath(targetPath);
                _settings = settings;
                _lockTimeout = settings.LockTimeout ?? OfficeFileWriteOptions.DefaultLockTimeout;
                if (KeepsStagingPermissions) OfficeTemporaryFile.ApplyOwnerOnlyUnixPermissions(temporaryPath);
            }

            private bool KeepsStagingPermissions => _settings.OwnerOnly || _settings.OwnerOnlyUnixPermissions;

            /// <summary>Makes one attempt. Returns null once the file is published, otherwise how long to wait before the next one.</summary>
            internal TimeSpan? TryPublish() {
                _elapsed.Start();
                if (_settings.ConflictPolicy == ConflictPolicy.FailIfExists) {
                    if (!TryMoveIfAbsent(_temporaryPath, _targetPath, applyDefaultPermissions: !KeepsStagingPermissions))
                        throw new IOException($"Destination file '{_targetPath}' already exists.");
                    return null;
                }

                if (!_settings.AllowReadOnlyUnixDestination || RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
                    EnsureDestinationWritable(_targetPath);
                // The destination can appear after the check. It is replaced below then.
                if (!File.Exists(_targetPath) && TryMoveIfAbsent(_temporaryPath, _targetPath, waitForClaim: true,
                    applyDefaultPermissions: !KeepsStagingPermissions)) return null;

                try {
                    Replace();
                    return null;
                } catch (PlatformNotSupportedException) when (_settings.AllowBackupFallback) {
                    ReplaceByMovingAside();
                    return null;
                } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
                    bool inUse = IsInUse(exception);
                    if (!inUse && (exception is UnauthorizedAccessException || !File.Exists(_temporaryPath))) throw;
                    if (MayRetry(inUse)) return NextDelay();
                    if (inUse) throw new OfficeFileInUseException(_targetPath, exception);
                    if (!_settings.AllowBackupFallback) throw;
                    // Some file systems reject a replacement even though moves are supported.
                    ReplaceByMovingAside();
                    return null;
                }
            }

            private void Replace() {
                if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                    // A rename installs the staging inode on Unix. Apply the existing destination's mode first so a
                    // restrictive document cannot be widened to the staging file's default permissions.
                    if (!KeepsStagingPermissions) OfficeTemporaryFile.CopyUnixFileMode(_targetPath, _temporaryPath);
                    File.Replace(_temporaryPath, _targetPath, destinationBackupFileName: null);
                    return;
                }

                if (TryRenameOverWindows(_temporaryPath, _targetPath, _settings.OwnerOnly)) return;
                // File.Replace keeps the access list of the file it replaces, so that file is restricted first.
                if (_settings.OwnerOnly) OfficeTemporaryFile.ApplyOwnerOnlyWindowsPermissions(_targetPath);
                File.Replace(_temporaryPath, _targetPath, destinationBackupFileName: null);
            }

            private void ReplaceByMovingAside() {
                // A move publishes the staging file's DACL; keep the replaced file's, as File.Replace does.
                if (!KeepsStagingPermissions && RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
                    OfficeTemporaryFile.CopyWindowsPermissions(_targetPath, _temporaryPath);
                ReplaceUsingBackup(_temporaryPath, _targetPath);
            }

            // A file in use is worth the whole timeout. Any other failure, such as a network share that briefly
            // stops answering, gets the default at most, so a real error is not held back.
            private bool MayRetry(bool inUse) {
                if (_lockTimeout == Timeout.InfiniteTimeSpan && inUse) return true;
                TimeSpan limit = _lockTimeout;
                if (!inUse && (limit > OfficeFileWriteOptions.DefaultLockTimeout || limit == Timeout.InfiniteTimeSpan))
                    limit = OfficeFileWriteOptions.DefaultLockTimeout;
                return _elapsed.Elapsed < limit;
            }

            private TimeSpan NextDelay() {
                int delay = _delay;
                _delay = Math.Min(_delay * 2, 200);
                return TimeSpan.FromMilliseconds(delay);
            }

            // Windows reports a file that is held open as a sharing violation or as access denied, depending on how it is held.
            private bool IsInUse(Exception exception) {
                if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return false;
                if (IsSharingViolation(exception)) return true;
                try {
                    using var probe = new FileStream(_targetPath, FileMode.Open, FileAccess.Read, FileShare.None);
                    return false;
                } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                    return IsSharingViolation(error);
                }
            }

            // ERROR_SHARING_VIOLATION and ERROR_LOCK_VIOLATION.
            private static bool IsSharingViolation(Exception exception) =>
                exception is IOException && (exception.HResult & 0xFFFF) is 32 or 33;
        }
    }
}
