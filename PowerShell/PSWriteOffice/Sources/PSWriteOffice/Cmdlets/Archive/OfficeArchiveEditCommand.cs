using System.Management.Automation;
using System.Text;
using System.Threading;
using OfficeIMO.Archives;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Archive;

/// <summary>Shared binding for the commands that change members of an existing ZIP, TAR or 7z archive in place.</summary>
public abstract class OfficeArchiveEditCommand : OfficeCmdlet {
    private readonly CancellationTokenSource _stop = new();

    /// <summary>Path to the ZIP, TAR or 7z archive to change, with FileSystem wildcard expansion. Each matching archive is changed.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public virtual string Path { get; set; } = string.Empty;

    /// <summary>Literal path to the ZIP, TAR or 7z archive to change. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = OfficeArchiveCmdletSupport.LiteralPathSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public virtual string LiteralPath { get; set; } = string.Empty;

    /// <summary>Encoder effort for rewritten content.</summary>
    [Parameter]
    public ArchiveCompressionLevel CompressionLevel { get; set; } = ArchiveCompressionLevel.Default;

    /// <summary>Finite limits and an optional password for reading the existing archive.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(ArchiveReaderOptions))]
    public ArchiveReaderOptions? Options { get; set; }

    /// <summary>Describes the change for -WhatIf and -Confirm.</summary>
    protected abstract string Action { get; }

    /// <summary>Records the change against the archive's current member names.</summary>
    protected abstract void Edit(ArchiveEdits edits);

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName.StartsWith(OfficeArchiveCmdletSupport.LiteralPathSet, StringComparison.Ordinal);
        string input = literal ? LiteralPath : Path;
        IReadOnlyList<string> archives;
        try {
            archives = OfficeArchiveCmdletSupport.ResolveArchives(this, input, literal, single: false);
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException) {
            ItemError(error, "archive-edit-failed", input);
            return;
        }
        foreach (string archive in archives) {
            try {
                if (!ShouldProcess(archive, Action)) continue;
                ArchiveEditor.Update(archive, Edit, new ArchiveWriterOptions { CompressionLevel = CompressionLevel }, Options, _stop.Token);
            } catch (OperationCanceledException) when (_stop.IsCancellationRequested) {
                return;
            } catch (Exception error) when (error is IOException or InvalidDataException or NotSupportedException or UnauthorizedAccessException or ArgumentException) {
                ItemError(error, "archive-edit-failed", archive);
            }
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Returns the ordinal of the named member or throws when it is absent.</summary>
    protected static int Require(ArchiveEdits edits, string entry) {
        int ordinal = OfficeArchiveCmdletSupport.FindOrdinal(edits.Names, entry);
        if (ordinal < 0) throw new FileNotFoundException("The archive has no member named '" + entry + "'.", entry);
        return ordinal;
    }
}

/// <summary>Adds or replaces one member of a ZIP, TAR or 7z archive.</summary>
/// <para>The member takes the content of -Value (a string, written as UTF-8 unless -Encoding names another encoding, or a byte
/// array) or of the file at -ContentPath. A member with the same path is replaced in place; otherwise the member is added at
/// the end. ZIP members that do not change keep their compressed bytes; TAR and 7z archives are rewritten. The archive is
/// replaced only when the new one is complete.</para>
/// <example><summary>Replace a configuration file and add a new one.</summary>
/// <code>Set-OfficeArchiveEntry -Path ./site.zip -Entry 'config/app.json' -Value '{ "debug": false }'
/// Set-OfficeArchiveEntry -Path ./site.zip -Entry 'images/logo.png' -ContentPath ./logo.png</code></example>
/// <example>
///   <summary>Add a file as a member.</summary>
///   <code>Set-OfficeArchiveEntry -Path ./site.zip -Entry 'images/logo.png' -ContentPath ./logo.png</code>
///   <para>Take the member's content from a file.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeArchiveEntry", SupportsShouldProcess = true, DefaultParameterSetName = PathValueSet)]
[OutputType(typeof(void))]
public sealed class SetOfficeArchiveEntryCommand : OfficeArchiveEditCommand {
    private const string PathValueSet = "PathValue", PathFileSet = "PathFile", LiteralPathValueSet = "LiteralPathValue", LiteralPathFileSet = "LiteralPathFile";

    /// <summary>Path to the ZIP, TAR or 7z archive to change, with FileSystem wildcard expansion. Each matching archive is changed.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = PathValueSet)]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = PathFileSet)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public override string Path { get => base.Path; set => base.Path = value; }

    /// <summary>Literal path to the ZIP, TAR or 7z archive to change. Binds from the pipeline by property name, including FullName and PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathValueSet)]
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathFileSet)]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public override string LiteralPath { get => base.LiteralPath; set => base.LiteralPath = value; }

    /// <summary>The member's path with forward slashes.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateNotNullOrEmpty]
    public string Entry { get; set; } = string.Empty;

    /// <summary>The new content: a string or a byte array.</summary>
    [Parameter(Mandatory = true, Position = 2, ParameterSetName = PathValueSet)]
    [Parameter(Mandatory = true, Position = 2, ParameterSetName = LiteralPathValueSet)]
    [ValidateNotNull]
    public object Value { get; set; } = string.Empty;

    /// <summary>Text encoding for a string value: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8 without a byte order mark.</summary>
    [Parameter(ParameterSetName = PathValueSet)]
    [Parameter(ParameterSetName = LiteralPathValueSet)]
    [OfficeEncodingTransformation]
    public Encoding? Encoding { get; set; }

    /// <summary>Literal path of a local file whose content becomes the member's.</summary>
    [Parameter(Mandatory = true, ParameterSetName = PathFileSet)]
    [Parameter(Mandatory = true, ParameterSetName = LiteralPathFileSet)]
    [ValidateNotNullOrEmpty]
    public string ContentPath { get; set; } = string.Empty;

    /// <inheritdoc />
    protected override string Action => "Set archive member " + Entry;

    /// <inheritdoc />
    protected override void Edit(ArchiveEdits edits) {
        ArchiveWriteEntry content;
        if (ParameterSetName.EndsWith("File", StringComparison.Ordinal)) {
            string source = OfficePath.ResolveInput(SessionState, ContentPath, literal: true).Single();
            content = ArchiveWriteEntry.File(Entry, () => new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.Read));
        } else {
            content = ArchiveWriteEntry.File(Entry, OfficeArchiveCmdletSupport.ToBytes(Value, Encoding ?? new UTF8Encoding(false)));
        }
        int ordinal = OfficeArchiveCmdletSupport.FindOrdinal(edits.Names, Entry);
        if (ordinal >= 0) edits.Replace(ordinal, content);
        else edits.Add(content);
    }
}

/// <summary>Removes members from a ZIP, TAR or 7z archive.</summary>
/// <para>Every named member must exist. Removing a directory record leaves the members beneath it. The archive is replaced
/// only when the new one is complete.</para>
/// <example><summary>Remove two members.</summary>
/// <code>Remove-OfficeArchiveEntry -Path ./site.zip -Entry 'drafts/old.md','notes.txt'</code></example>
/// <example>
///   <summary>Preview a removal.</summary>
///   <code>Remove-OfficeArchiveEntry -Path ./site.tar -Entry 'notes.txt' -WhatIf</code>
///   <para>Show what would change without writing the archive.</para>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficeArchiveEntry", SupportsShouldProcess = true, DefaultParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
[OutputType(typeof(void))]
public sealed class RemoveOfficeArchiveEntryCommand : OfficeArchiveEditCommand {
    /// <summary>Member paths with forward slashes.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateNotNullOrEmpty]
    public string[] Entry { get; set; } = Array.Empty<string>();

    /// <inheritdoc />
    protected override string Action => "Remove archive members " + string.Join(", ", Entry);

    /// <inheritdoc />
    protected override void Edit(ArchiveEdits edits) {
        foreach (string entry in Entry) edits.Remove(Require(edits, entry));
    }
}

/// <summary>Renames one member of a ZIP, TAR or 7z archive.</summary>
/// <para>ZIP members keep their compressed bytes. Renaming a directory record leaves the names beneath it unchanged. The
/// archive is replaced only when the new one is complete.</para>
/// <example><summary>Rename a member.</summary>
/// <code>Rename-OfficeArchiveEntry -Path ./site.zip -Entry 'readme.txt' -NewName 'README.md'</code></example>
/// <example>
///   <summary>Move a member to a folder.</summary>
///   <code>Rename-OfficeArchiveEntry -Path ./site.7z -Entry 'logo.png' -NewName 'images/logo.png'</code>
///   <para>Renaming can change the member's folder.</para>
/// </example>
[Cmdlet(VerbsCommon.Rename, "OfficeArchiveEntry", SupportsShouldProcess = true, DefaultParameterSetName = OfficeArchiveCmdletSupport.PathSet)]
[OutputType(typeof(void))]
public sealed class RenameOfficeArchiveEntryCommand : OfficeArchiveEditCommand {
    /// <summary>The member's current path with forward slashes.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateNotNullOrEmpty]
    public string Entry { get; set; } = string.Empty;

    /// <summary>The member's new path with forward slashes.</summary>
    [Parameter(Mandatory = true, Position = 2), ValidateNotNullOrEmpty]
    public string NewName { get; set; } = string.Empty;

    /// <inheritdoc />
    protected override string Action => "Rename archive member " + Entry + " to " + NewName;

    /// <inheritdoc />
    protected override void Edit(ArchiveEdits edits) => edits.Rename(Require(edits, Entry), NewName);
}
