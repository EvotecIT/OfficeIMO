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
///   <code>Open-OfficeAccess -Path ./contacts.accdb -ReadOnly -TableName Contacts | Get-OfficeAccessRow -TableName Contacts</code>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeAccess", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(AccessDocument), typeof(FileInfo))]
public sealed class OpenOfficeAccessCommand : OfficeLifecycleCmdlet<AccessDocument> {
    /// <summary>Block that edits the database. The file is saved and closed when the block completes; without a block the open database is returned.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 1)]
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
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    public string Path { get; set; } = string.Empty;

    /// <summary>Exact input path without wildcard expansion.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName")]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Open without allowing edits.</summary>
    [Parameter]
    public SwitchParameter ReadOnly { get; set; }

    /// <summary>Names of the user tables to read. Requires ReadOnly, because editing needs the complete database.</summary>
    [Parameter]
    public string[]? TableName { get; set; }

    /// <summary>Maximum source size in bytes.</summary>
    [Parameter]
    [ValidateRange(1L, int.MaxValue)]
    public long MaxInputBytes { get; set; } = 67108864;

    /// <summary>Maximum rows traversed by each native reader.</summary>
    [Parameter]
    [ValidateRange(1L, long.MaxValue)]
    public long MaxRows { get; set; } = 1000000;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (TableName != null && !ReadOnly) throw new PSArgumentException("TableName reads part of the database. Add ReadOnly.");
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

    private AccessDocument Load(string path) => AccessDocument.Load(path, new AccessLoadOptions {
        AccessMode = ReadOnly ? DocumentAccessMode.ReadOnly : DocumentAccessMode.ReadWrite, PersistenceMode = DocumentPersistenceMode.Explicit,
        TableNames = TableName, MaxInputBytes = MaxInputBytes, MaxRows = MaxRows
    });
}
