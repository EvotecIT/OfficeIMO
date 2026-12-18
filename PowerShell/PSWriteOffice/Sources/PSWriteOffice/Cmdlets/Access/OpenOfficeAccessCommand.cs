using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Opens an Access database without running its queries, macros, VBA or linked connections.</summary>
/// <example>
///   <summary>Change rows and save the database when the block completes.</summary>
///   <code>Open-OfficeAccess -Path ./contacts.accdb {
///     Get-OfficeAccessTable Contacts | Set-OfficeAccessRow -Key 12 -InputObject @{ DisplayName = 'Ada' }
/// }</code>
/// </example>
/// <example>
///   <summary>Read one table without allowing changes.</summary>
///   <code>Open-OfficeAccess -Path ./contacts.accdb -ReadOnly -Table Contacts | Get-OfficeAccessRow -Table Contacts</code>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeAccess", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(AccessDocument), typeof(FileInfo))]
public sealed class OpenOfficeAccessCommand : OfficeLifecycleCmdlet<AccessDocument> {
    /// <summary>Block that edits the database. The file is saved and closed when the block completes; without a block the open database is returned.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 0)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved FileInfo after the block completes.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Accept reductions reported when the block's changes are saved.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Literal database filename.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Open without allowing edits.</summary>
    [Parameter]
    public SwitchParameter ReadOnly { get; set; }

    /// <summary>Names of the user tables to read. Requires ReadOnly, because editing needs the complete database.</summary>
    [Parameter]
    public string[]? Table { get; set; }

    /// <summary>Native load options or a hashtable of their properties, such as MaxInputBytes, MaxRows and MaxPages.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(AccessLoadOptions)), ValidateNotNull]
    public AccessLoadOptions? LoadOptions { get; set; }

    /// <summary>Loads with the engine's limits for databases from outside. These open read-only. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Table != null && !ReadOnly) throw new PSArgumentException("Table reads part of the database. Add ReadOnly.");
        if (Untrusted.IsPresent && LoadOptions != null) throw new PSArgumentException("Use either -Untrusted or -LoadOptions.");
        if (Content != null && ReadOnly) throw new PSArgumentException("A content block saves its changes. Omit ReadOnly.");
        foreach (var path in OfficePath.ResolveInput(SessionState, ParameterSetName == "LiteralPath" ? LiteralPath : Path, ParameterSetName == "LiteralPath", allowDirectory: false)) {
            if (Content == null) {
                RunDocument(path, false, false, source => Load(source!), (_, _, _) => null);
                continue;
            }
            if (!ShouldProcess(path, "Save document")) continue;
            // The database saves over its own source: that keeps the lock-file and changed-source checks,
            // and leaves the file alone when the block changed nothing.
            using AccessDocument document = Load(path);
            using (OfficeDocumentContext.Push(document)) Content.InvokeReturnAsIs();
            if (Stopping) throw new PipelineStoppedException();
            document.Save(new AccessSaveOptions { LossPolicy = AllowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail });
            if (PassThru) WriteObject(new FileInfo(path));
        }
    }

    private AccessDocument Load(string path) {
        AccessLoadOptions options = Untrusted.IsPresent ? AccessLoadOptions.UntrustedDefaults : LoadOptions?.Clone() ?? new AccessLoadOptions();
        if (ReadOnly.IsPresent) options.AccessMode = OfficeDocumentAccessMode.ReadOnly;
        options.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
        if (Table != null) options.TableNames = Table;
        return AccessDocument.Load(path, options);
    }
}
