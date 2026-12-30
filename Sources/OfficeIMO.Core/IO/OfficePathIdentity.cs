using Microsoft.Win32.SafeHandles;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeIMO.Internal {
    /// <summary>Provides strict physical, link-aware path identity for trusted in-process consumers.</summary>
    internal static partial class OfficePathIdentity {
        // iOS ARM64 uses the same public stat ABI and filesystem flags as macOS.
        private static bool IsIosFileSystem =>
            RuntimeInformation.IsOSPlatform(OSPlatform.Create("IOS")) &&
            RuntimeInformation.ProcessArchitecture == Architecture.Arm64;

        internal static bool IsDarwinFileSystem =>
            RuntimeInformation.IsOSPlatform(OSPlatform.OSX) || IsIosFileSystem;

        internal static bool SupportsPhysicalIdentity =>
            RuntimeInformation.IsOSPlatform(OSPlatform.Windows) ||
            RuntimeInformation.IsOSPlatform(OSPlatform.Linux) ||
            IsDarwinFileSystem;

        internal static string Normalize(string path) {
            string identity = ResolvePhysicalPath(path);
            return Normalize(identity, IsCaseInsensitiveFileSystem(identity));
        }

        /// <summary>Identifies an entry being replaced by its physical parent and name, independent of the entry's current inode or existence.</summary>
        /// <remarks>Parent aliases share a key. The final entry is not followed because publication replaces that entry itself.</remarks>
        internal static string NormalizeDirectoryEntry(string path) {
            string fullPath = TrimEndingDirectorySeparators(Path.GetFullPath(path));
            string? parent = Path.GetDirectoryName(fullPath);
            if (string.IsNullOrEmpty(parent)) throw new ArgumentException("Publication requires a parent directory.", nameof(path));
            string physicalParent = ResolvePhysicalPath(parent);
            return Normalize(Path.Combine(physicalParent, Path.GetFileName(fullPath)),
                IsCaseInsensitiveFileSystem(physicalParent));
        }

        internal static string ResolvePhysicalPath(string path) {
            string fullPath = ResolveLinkSegments(Path.GetFullPath(path));
            string existingPath = TrimEndingDirectorySeparators(fullPath);
            var missingSegments = new Stack<string>();
            string resolvedPath;
            while (!TryResolveExistingPhysicalPath(existingPath, out resolvedPath)) {
                if (HasUnresolvedLinkEntry(existingPath)) {
                    throw new IOException("Could not safely resolve linked path '" + existingPath + "'.");
                }
                string? parent = Path.GetDirectoryName(existingPath);
                if (string.IsNullOrEmpty(parent) || string.Equals(parent, existingPath, StringComparison.Ordinal)) {
                    return fullPath;
                }
                string name = Path.GetFileName(existingPath);
                if (!string.IsNullOrEmpty(name)) missingSegments.Push(name);
                existingPath = parent;
            }

            foreach (string segment in missingSegments) resolvedPath = Path.Combine(resolvedPath, segment);
            return TrimEndingDirectorySeparators(Path.GetFullPath(resolvedPath));
        }

        internal static bool AreEquivalent(string left, string right) {
            string leftPath = ResolvePhysicalPath(left);
            string rightPath = ResolvePhysicalPath(right);
            if (TryGetPathAnchor(leftPath, out OfficePhysicalFileIdentity leftAnchor,
                    out string leftTail, out string leftExisting) &&
                TryGetPathAnchor(rightPath, out OfficePhysicalFileIdentity rightAnchor,
                    out string rightTail, out string rightExisting)) {
                if (!AreIdentitiesEquivalent(leftAnchor, rightAnchor)) return false;
                bool caseInsensitive = IsPotentiallyCaseInsensitiveFileSystem(leftExisting) ||
                    IsPotentiallyCaseInsensitiveFileSystem(rightExisting);
                return string.Equals(NormalizeMissingTail(leftTail, caseInsensitive),
                    NormalizeMissingTail(rightTail, caseInsensitive), StringComparison.Ordinal);
            }

            return string.Equals(Normalize(leftPath), Normalize(rightPath), StringComparison.Ordinal);
        }

        /// <summary>Builds a physical identity key, including the normalized missing tail for a prospective path.</summary>
        /// <remarks>Use within one inspection pass; filesystem changes can invalidate a previously obtained key.</remarks>
        internal static string GetPathIdentityKey(string path) {
            string physicalPath = ResolvePhysicalPath(path);
            if (TryGetPathAnchor(physicalPath, out OfficePhysicalFileIdentity anchor,
                    out string tail, out string existingPath)) {
                return "identity:" + anchor.ToStableKey() + "|" +
                    NormalizeMissingTail(tail, IsPotentiallyCaseInsensitiveFileSystem(existingPath));
            }
            return "path:" + Normalize(physicalPath);
        }

        internal static string Normalize(string path, bool caseInsensitive) {
            string identity = Path.GetFullPath(path);
            if (IsDarwinFileSystem) identity = identity.Normalize(NormalizationForm.FormC);
            return caseInsensitive ? identity.ToUpperInvariant() : identity;
        }

        internal static StringComparer GetComparer(string path) =>
            IsCaseInsensitiveFileSystem(path) ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;

        internal static StringComparison GetComparison(string path) =>
            IsCaseInsensitiveFileSystem(path) ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

        /// <summary>Whether a path may lie in a folder that must not be touched, such as the source of a conversion.</summary>
        /// <remarks>Names that differ only in letter case count as the same unless the file system says otherwise.</remarks>
        internal static bool IsSameOrDescendant(string candidatePath, string rootPath) {
            string candidate = ResolvePhysicalPath(candidatePath);
            string root = ResolvePhysicalPath(rootPath);
            if (TryGetPathMetadata(root, out OfficeFileMetadata rootMetadata) &&
                ExistingAncestryContainsIdentity(candidate, rootMetadata.Identity)) {
                return true;
            }

            return IsNameWithin(candidate, root, IsPotentiallyCaseInsensitiveFileSystem(root));
        }

        /// <summary>Whether a path certainly lies in a folder, so that a file named by a document may be opened.</summary>
        /// <remarks>
        /// An existing folder is recognized by its identity, never by a name that differs in letter case. Platforms without file
        /// identities follow links through the runtime.
        /// </remarks>
        internal static bool IsContainedIn(string candidatePath, string rootPath) {
            if (!SupportsPhysicalIdentity) return IsContainedInByRuntimeLinks(candidatePath, rootPath);
            string candidate = ResolvePhysicalPath(candidatePath);
            string root = ResolvePhysicalPath(rootPath);
            bool rootExists = TryGetPathMetadata(root, out OfficeFileMetadata rootMetadata);
            if (rootExists && ExistingAncestryContainsIdentity(candidate, rootMetadata.Identity)) return true;
            return IsNameWithin(candidate, root, !rootExists && IsCaseInsensitiveFileSystem(root));
        }

        internal static bool IsContainedInByRuntimeLinks(string candidatePath, string rootPath) => IsNameWithin(
            ResolveLinksInOrder(candidatePath, TryReadRuntimeLinkTarget, null),
            ResolveLinksInOrder(rootPath, TryReadRuntimeLinkTarget, null), caseInsensitive: false);

        /// <summary>Whether the full path starts with the folder's, without looking at links.</summary>
        internal static bool IsNameWithin(string path, string folder) =>
            IsNameWithin(path, folder, IsConservativelyCaseInsensitivePlatform);

        private static bool IsNameWithin(string path, string folder, bool caseInsensitive) {
            string candidate = Normalize(path, caseInsensitive);
            string root = TrimEndingDirectorySeparators(Normalize(folder, caseInsensitive));
            return string.Equals(candidate, root, StringComparison.Ordinal) ||
                candidate.StartsWith(DirectoryPrefix(root), StringComparison.Ordinal);
        }

        /// <summary>Checks an entry and its existing parents against a previously captured file or directory identity.</summary>
        internal static bool IsAtOrWithinIdentity(string path, OfficePhysicalFileIdentity identity) =>
            ExistingAncestryContainsIdentity(ResolvePhysicalPath(path), identity);

        internal static bool HasMultipleLinks(string path) {
            return TryGetPathMetadata(Path.GetFullPath(path), out OfficeFileMetadata metadata) &&
                metadata.LinkCount > 1;
        }

        internal static string GetPhysicalIdentityKey(string path) =>
            GetMetadata(ResolvePhysicalPath(path)).Identity.ToStableKey();

        internal static string GetPhysicalIdentityKey(string path, SafeFileHandle handle) =>
            GetMetadata(path, handle).Identity.ToStableKey();

        internal static OfficeFileMetadata GetMetadata(string path) => GetMetadata(path, allowOpenedNameFallback: false);

        internal static OfficeFileMetadata GetMetadata(string path, bool allowOpenedNameFallback) {
            string fullPath = Path.GetFullPath(path);
            if (!TryGetPathMetadata(fullPath, out OfficeFileMetadata metadata, allowOpenedNameFallback)) {
                throw new FileNotFoundException("The filesystem entry does not exist.", fullPath);
            }
            return metadata;
        }

        internal static OfficeFileMetadata GetMetadata(string path, SafeFileHandle handle) =>
            GetMetadata(path, handle, allowOpenedNameFallback: false);

        internal static OfficeFileMetadata GetMetadata(string path, SafeFileHandle handle, bool allowOpenedNameFallback) {
            if (handle == null || handle.IsInvalid || handle.IsClosed) {
                throw new IOException("The filesystem handle is not available for identity inspection.");
            }
            string fullPath = Path.GetFullPath(path);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return GetWindowsMetadata(fullPath, handle, allowOpenedNameFallback);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsDarwinFileSystem) {
                return GetUnixMetadata(handle);
            }
            throw new PlatformNotSupportedException("Physical file identity is not supported on this platform.");
        }

        internal static SafeFileHandle OpenDirectoryForIdentity(string path, out string physicalPath) {
            ArgumentNullException.ThrowIfNull(path);
            string fullPath = Path.GetFullPath(path);
            SafeFileHandle handle;
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                handle = OpenWindowsDirectoryForIdentity(fullPath);
            } else if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) ||
                       IsDarwinFileSystem) {
                handle = OpenUnixDirectoryForIdentity(fullPath);
            } else {
                throw new PlatformNotSupportedException("Directory identity is not supported on this platform.");
            }
            try {
                physicalPath = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
                    ? GetWindowsFinalPath(handle)
                    : GetUnixOpenedPath(handle) ?? ResolvePhysicalPath(fullPath);
                EnsurePathMatchesOpenedDirectory(fullPath, handle);
                return handle;
            } catch {
                handle.Dispose();
                throw;
            }
        }

        internal static void EnsurePathMatchesOpenedDirectory(string path, SafeFileHandle handle) {
            ArgumentNullException.ThrowIfNull(path);
            OfficeFileMetadata opened = GetMetadata(path, handle);
            if (!opened.IsDirectory) {
                throw new InvalidDataException("The opened filesystem entry is not a directory.");
            }
            try {
                OfficeFileMetadata current = GetMetadata(path);
                if (!current.IsDirectory || !AreIdentitiesEquivalent(current.Identity, opened.Identity)) {
                    throw new InvalidDataException("The source directory changed while it was being read.");
                }
            } catch (InvalidDataException) {
                throw;
            } catch (Exception exception) when (exception is IOException ||
                                                 exception is UnauthorizedAccessException) {
                throw new InvalidDataException("The source directory changed while it was being read.", exception);
            }
        }

        internal static FileStream OpenRegularFileForRead(string path, string physicalRoot, int bufferSize,
            FileShare share = FileShare.Read) =>
            OpenRegularFileForRead(path, physicalRoot, bufferSize, share, out _);

        /// <summary>Opens a regular file that other programs may be writing to, without locking it.</summary>
        /// <remarks>
        /// On Unix a <see cref="FileStream"/> made from a path always takes a lock. On macOS that lock and the byte range locks of
        /// SQLite exclude each other, so the open fails while a database is written, and the database can't be written while it is open.
        /// </remarks>
        internal static FileStream OpenForReadWithoutLock(string path, int bufferSize) {
            ArgumentException.ThrowIfNullOrEmpty(path);
            if (!RuntimeInformation.IsOSPlatform(OSPlatform.Linux) && !IsDarwinFileSystem)
                return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, bufferSize, FileOptions.SequentialScan);
            return OpenUnixRegularFileForRead(path, bufferSize, asManaged: true);
        }

        /// <summary>Opens a regular file inside <paramref name="physicalRoot"/> and returns the opened file's physical path.</summary>
        internal static FileStream OpenRegularFileForRead(string path, string physicalRoot, int bufferSize,
            FileShare share, out string openedPhysicalPath) {
            ArgumentNullException.ThrowIfNull(path);
            ArgumentNullException.ThrowIfNull(physicalRoot);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(bufferSize);
            string fullPath = Path.GetFullPath(path);
            FileStream stream;
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                stream = OpenWindowsRegularFileForRead(fullPath, bufferSize, share);
            } else if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsDarwinFileSystem) {
                stream = OpenUnixRegularFileForRead(fullPath, bufferSize);
            } else {
                throw new PlatformNotSupportedException("Regular-file opening is not supported on this platform.");
            }
            try {
                string? openedPath = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
                    ? GetWindowsFinalPath(stream.SafeFileHandle)
                    : GetUnixOpenedPath(stream.SafeFileHandle);
                string? verifiedPath = null;
                bool isWithinRoot = openedPath != null
                    ? IsPhysicalPathWithinRoot(openedPath, physicalRoot)
                    : (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsIosFileSystem)
                        && IsOpenedFileWithinRootByIdentity(fullPath, physicalRoot, stream.SafeFileHandle, out verifiedPath);
                if (!isWithinRoot) {
                    throw new InvalidDataException("The opened filesystem entry resolves outside the source directory.");
                }
                // Without a handle path, report the path the identity check matched to the handle; resolving the
                // path again could follow a link replaced in the meantime.
                openedPhysicalPath = openedPath ?? verifiedPath!;
                return stream;
            } catch {
                stream.Dispose();
                throw;
            }
        }

        internal static bool IsOpenedFileWithinRootByIdentity(string path, string physicalRoot,
            SafeFileHandle handle) => IsOpenedFileWithinRootByIdentity(path, physicalRoot, handle, out _);

        private static bool IsOpenedFileWithinRootByIdentity(string path, string physicalRoot,
            SafeFileHandle handle, out string? verifiedPath) {
            verifiedPath = null;
            string resolvedPath = ResolvePhysicalPath(path);
            if (!IsPhysicalPathWithinRoot(resolvedPath, physicalRoot)) return false;
            OfficeFileMetadata pathMetadata = GetMetadata(resolvedPath);
            OfficeFileMetadata handleMetadata = GetMetadata(resolvedPath, handle);
            if (!AreIdentitiesEquivalent(pathMetadata.Identity, handleMetadata.Identity)) return false;
            verifiedPath = resolvedPath;
            return true;
        }

        private static bool IsPhysicalPathWithinRoot(string candidatePath, string physicalRoot) {
            string root = TrimEndingDirectorySeparators(Path.GetFullPath(physicalRoot));
            bool caseInsensitive = IsCaseInsensitiveFileSystem(root);
            string candidate = Normalize(candidatePath, caseInsensitive);
            string normalizedRoot = TrimEndingDirectorySeparators(Normalize(root, caseInsensitive));
            return candidate.StartsWith(DirectoryPrefix(normalizedRoot), StringComparison.Ordinal);
        }

        private static string DirectoryPrefix(string normalizedRoot) =>
            normalizedRoot.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                || normalizedRoot.EndsWith(Path.AltDirectorySeparatorChar.ToString(), StringComparison.Ordinal)
                    ? normalizedRoot
                    : normalizedRoot + Path.DirectorySeparatorChar;

        internal static bool IsCaseInsensitiveFileSystem(string path) {
            if (!SupportsPhysicalIdentity) return IsConservativelyCaseInsensitivePlatform;
            return TryGetFileSystemCaseBehavior(path, out bool caseInsensitive)
                ? caseInsensitive
                : IsConservativelyCaseInsensitivePlatform;
        }

        private static bool IsPotentiallyCaseInsensitiveFileSystem(string path) =>
            !TryGetFileSystemCaseBehavior(path, out bool caseInsensitive) || caseInsensitive;

        private static bool TryGetFileSystemCaseBehavior(string path, out bool caseInsensitive) {
            caseInsensitive = false;
            string fullPath = Path.GetFullPath(path);
            string? existingPath = TrimEndingDirectorySeparators(fullPath);
            OfficeFileMetadata existingMetadata = default(OfficeFileMetadata);
            while (!string.IsNullOrEmpty(existingPath) &&
                   !TryGetPathMetadata(existingPath, out existingMetadata)) {
                existingPath = Path.GetDirectoryName(existingPath);
            }
            if (string.IsNullOrEmpty(existingPath)) return false;

            string? directory = existingMetadata.IsDirectory ? existingPath : Path.GetDirectoryName(existingPath);
            if (string.IsNullOrEmpty(directory)) return false;

            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows) &&
                TryGetWindowsDirectoryCaseInsensitive(directory, out caseInsensitive)) return true;
            if (TryGetPathMetadata(directory, out OfficeFileMetadata directoryMetadata) && directoryMetadata.IsDirectory) {
                if ((RuntimeInformation.IsOSPlatform(OSPlatform.Linux) ||
                     IsDarwinFileSystem) &&
                    TryGetUnixDirectoryCaseInsensitive(directory, out caseInsensitive)) return true;
                try {
                    foreach (string entry in Directory.EnumerateFileSystemEntries(directory))
                        if (TryDetectFromExistingName(entry, out caseInsensitive)) return true;
                } catch (IOException) {
                } catch (UnauthorizedAccessException) {
                }
            }
            return false;
        }

        private static bool IsConservativelyCaseInsensitivePlatform =>
            RuntimeInformation.IsOSPlatform(OSPlatform.Windows) || IsDarwinFileSystem;

        private static bool TryResolveExistingPhysicalPath(string path, out string resolvedPath) {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return TryResolveWindowsExistingPath(path, out resolvedPath);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsDarwinFileSystem) {
                return TryResolveUnixExistingPath(path, out resolvedPath);
            }
            throw new PlatformNotSupportedException("Physical path resolution is not supported on this platform.");
        }

        private static bool TryDetectFromExistingName(string path, out bool caseInsensitive) {
            caseInsensitive = false;
            string existingPath = TrimEndingDirectorySeparators(path);
            string? parent = Path.GetDirectoryName(existingPath);
            string name = Path.GetFileName(existingPath);
            if (string.IsNullOrEmpty(parent) || string.IsNullOrEmpty(name)) return false;

            int letterIndex = -1;
            for (int index = name.Length - 1; index >= 0; index--) {
                if (char.IsLetter(name[index])) { letterIndex = index; break; }
            }
            if (letterIndex < 0) return false;

            char original = name[letterIndex];
            char alternate = char.IsUpper(original) ? char.ToLowerInvariant(original) : char.ToUpperInvariant(original);
            if (alternate == original) return false;
            var alternateName = new StringBuilder(name);
            alternateName[letterIndex] = alternate;
            string alternatePath = Path.Combine(parent, alternateName.ToString());
            if (!TryGetPathMetadata(alternatePath, out _)) return true;

            try {
                int matches = Directory.EnumerateFileSystemEntries(parent)
                    .Count(entry => string.Equals(Path.GetFileName(entry), name, StringComparison.OrdinalIgnoreCase));
                caseInsensitive = matches <= 1;
                return true;
            } catch (IOException) {
                return false;
            } catch (UnauthorizedAccessException) {
                return false;
            }
        }

        private static bool ExistingAncestryContainsIdentity(string path, OfficePhysicalFileIdentity expected) {
            string? candidate = TrimEndingDirectorySeparators(Path.GetFullPath(path));
            while (!string.IsNullOrEmpty(candidate)) {
                if (TryGetPathMetadata(candidate, out OfficeFileMetadata observed) &&
                    AreIdentitiesEquivalent(observed.Identity, expected)) return true;
                string? parent = Path.GetDirectoryName(candidate);
                if (string.IsNullOrEmpty(parent) || string.Equals(parent, candidate, StringComparison.Ordinal)) break;
                candidate = parent;
            }
            return false;
        }

        /// <summary>Reads an existing entry's metadata, allowing an opened Windows name for authority when explicitly requested.</summary>
        internal static bool TryGetPathMetadata(string path, out OfficeFileMetadata metadata, bool allowOpenedNameFallback = false) {
            string fullPath = Path.GetFullPath(path);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                return TryGetWindowsMetadata(fullPath, out metadata, allowOpenedNameFallback);
            }
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsDarwinFileSystem) {
                return TryGetUnixMetadata(fullPath, out metadata);
            }
            throw new PlatformNotSupportedException("Physical file identity is not supported on this platform.");
        }

        private static bool TryGetPathAnchor(string path, out OfficePhysicalFileIdentity identity,
            out string relativeTail, out string existingPath) {
            existingPath = TrimEndingDirectorySeparators(Path.GetFullPath(path));
            var missing = new Stack<string>();
            OfficeFileMetadata metadata;
            while (!TryGetPathMetadata(existingPath, out metadata)) {
                if (HasUnresolvedLinkEntry(existingPath)) {
                    throw new IOException("Could not safely inspect linked path '" + existingPath + "'.");
                }
                string? parent = Path.GetDirectoryName(existingPath);
                if (string.IsNullOrEmpty(parent) || string.Equals(parent, existingPath, StringComparison.Ordinal)) {
                    identity = default(OfficePhysicalFileIdentity);
                    relativeTail = string.Empty;
                    return false;
                }
                string name = Path.GetFileName(existingPath);
                if (!string.IsNullOrEmpty(name)) missing.Push(name);
                existingPath = parent;
            }
            identity = metadata.Identity;
            relativeTail = string.Join("/", missing.ToArray());
            return true;
        }

        /// <summary>Compares identities and rejects ambiguous numeric matches across filesystem authorities.</summary>
        internal static bool AreIdentitiesEquivalent(OfficePhysicalFileIdentity left,
            OfficePhysicalFileIdentity right) {
            if (!left.HasSameNumericIdentity(right)) return false;
            if (left.HasSameAuthority(right)) return true;
            throw new IOException("Matching filesystem identifiers came from different authorities and cannot be compared safely.");
        }

        private static string NormalizeMissingTail(string tail, bool caseInsensitive) {
            string normalized = tail.Replace(Path.DirectorySeparatorChar, '/').Replace(Path.AltDirectorySeparatorChar, '/');
            if (IsDarwinFileSystem) normalized = normalized.Normalize(NormalizationForm.FormC);
            return caseInsensitive ? normalized.ToUpperInvariant() : normalized;
        }

        private delegate bool LinkReader(string path, out string? target);

        private static string ResolveLinkSegments(string path) {
            if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                return ResolveLinksInOrder(path, TryReadLinkTarget, current => {
                    if (TryGetPathMetadata(current, out _)) return true;
                    if (HasUnresolvedLinkEntry(current)) throw new IOException("Could not safely resolve linked path '" + current + "'.");
                    return false;
                });
            }
            string current = Path.GetFullPath(path);
            for (int pass = 0; pass < 40; pass++) {
                string resolved = ResolveLinkPass(current);
                if (string.Equals(current, resolved, StringComparison.Ordinal)) return resolved;
                current = resolved;
            }
            throw new IOException("Linked path resolution exceeded the supported depth.");
        }

        /// <summary>Follows links one name at a time, as Unix does: <c>..</c> in a link target leaves the folder the names before it led to.</summary>
        /// <param name="path">The path to follow.</param>
        /// <param name="readLink">Reads the target of a link.</param>
        /// <param name="exists">Whether an entry exists; the names after a missing one are kept as they are. Null checks every name for a link.</param>
        private static string ResolveLinksInOrder(string path, LinkReader readLink, Func<string, bool>? exists) {
            string fullPath = Path.GetFullPath(path);
            string current = Path.GetPathRoot(fullPath) ?? string.Empty;
            var names = new Stack<string>();
            PushNames(names, fullPath.Substring(current.Length));
            int links = 0;
            while (names.Count > 0) {
                string name = names.Pop();
                if (name == ".") continue;
                if (name == "..") {
                    current = Path.GetDirectoryName(current) ?? current;
                    continue;
                }
                string next = Path.Combine(current, name);
                if (readLink(next, out string? target)) {
                    if (++links > 40) throw new IOException("Linked path resolution exceeded the supported depth.");
                    string targetRoot = Path.IsPathRooted(target!) ? Path.GetPathRoot(target!)! : string.Empty;
                    if (targetRoot.Length > 0) current = targetRoot;
                    PushNames(names, target!.Substring(targetRoot.Length));
                    continue;
                }
                current = next;
                if (exists != null && !exists(current)) {
                    while (names.Count > 0) current = Path.Combine(current, names.Pop());
                }
            }
            return TrimEndingDirectorySeparators(Path.GetFullPath(current));
        }

        private static void PushNames(Stack<string> names, string path) {
            string[] parts = path.Split(new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar }, StringSplitOptions.RemoveEmptyEntries);
            for (int index = parts.Length - 1; index >= 0; index--) names.Push(parts[index]);
        }

        private static bool TryReadRuntimeLinkTarget(string path, out string? target) {
#if NET8_0_OR_GREATER
            target = new FileInfo(path).LinkTarget;
            return target != null;
#else
            target = null;
            try {
                if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Could not safely resolve linked path '" + path + "'.");
            } catch (Exception error) when (error is FileNotFoundException or DirectoryNotFoundException) {
            }
            return false;
#endif
        }

        private static string ResolveLinkPass(string path) {
            string fullPath = Path.GetFullPath(path);
            string? root = Path.GetPathRoot(fullPath);
            if (string.IsNullOrEmpty(root)) return fullPath;
            string current = root!;
            string[] segments = fullPath.Substring(root!.Length).Split(
                new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar },
                StringSplitOptions.RemoveEmptyEntries);
            for (int index = 0; index < segments.Length; index++) {
                current = Path.Combine(current, segments[index]);
                if (IsOrdinaryWindowsEntry(current)) continue;
                if (TryReadLinkTarget(current, out string? target)) {
                    current = Path.GetFullPath(Path.IsPathRooted(target!)
                        ? target!
                        : Path.Combine(Path.GetDirectoryName(current)!, target!));
                    continue;
                }
                if (!TryGetPathMetadata(current, out _)) {
                    if (HasUnresolvedLinkEntry(current)) {
                        throw new IOException("Could not safely resolve linked path '" + current + "'.");
                    }
                    for (int remainder = index + 1; remainder < segments.Length; remainder++) {
                        current = Path.Combine(current, segments[remainder]);
                    }
                    break;
                }
            }
            return TrimEndingDirectorySeparators(Path.GetFullPath(current));
        }

        internal static bool TryReadLinkTarget(string path, out string? target) {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return TryReadWindowsLinkTarget(path, out target);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsDarwinFileSystem) {
                return TryReadUnixLinkTarget(path, out target);
            }
            target = null;
            return false;
        }

        private static bool HasUnresolvedLinkEntry(string path) {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return HasWindowsReparsePoint(path);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || IsDarwinFileSystem) {
                return IsUnixLink(path);
            }
            return false;
        }

        private static string TrimEndingDirectorySeparators(string path) {
            string root = Path.GetPathRoot(path) ?? string.Empty;
            int length = path.Length;
            while (length > root.Length &&
                   (path[length - 1] == Path.DirectorySeparatorChar || path[length - 1] == Path.AltDirectorySeparatorChar)) {
                length--;
            }
            return length == path.Length ? path : path.Substring(0, length);
        }
    }
}
