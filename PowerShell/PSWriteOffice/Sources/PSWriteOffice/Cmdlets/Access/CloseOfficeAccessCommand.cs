using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Closes a native database without implicitly saving it.</summary>
/// <example>
///   <summary>Closes a native database without implicitly saving it.</summary>
///   <code>$database | Close-OfficeAccess</code>
/// </example>
/// <example>
///   <summary>Read the schema and close.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$database = Open-OfficeAccess -Path .\Data\Sales.accdb
/// Get-OfficeAccessTable -Document $database
/// Close-OfficeAccess -Document $database</code>
///   <para>Lists the tables of a database and releases it.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeAccess", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficeAccessCommand : PSCmdlet {
    /// <summary>Live database document.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public AccessDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        Document.Dispose();
    }
}
