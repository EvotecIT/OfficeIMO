using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Creates a native Access database without a provider, seed file or execution.</summary>
/// <para>A path associates a live model without writing it; a content block atomically saves and closes it. The .mdb or .accdb extension selects the native file family.</para>
/// <example><summary>Create a contacts table.</summary><code>New-OfficeAccess -Path ./Contacts.accdb {
///     AccessTable Contacts { AccessColumn ContactId -Type AutoNumber -PrimaryKey; AccessColumn DisplayName -MaxLength 100 }
/// }</code></example>
/// <example>
///   <summary>Build an asset database from CSV.</summary>
///   <code>$assets = Import-OfficeCsv -Path .\Data\Assets.csv -InferSchema
/// New-OfficeAccess -Path .\Data\Assets.accdb -Title 'IT assets' {
///     AccessTable Assets {
///         AccessColumn Id -Type AutoNumber
///         AccessColumn AssetTag -MaxLength 20
///         AccessColumn Model -MaxLength 120
///         AccessColumn PurchaseDate -Type DateTime
///         AccessColumn Cost -Type Currency
///         $assets | AccessRow
///     }
/// }</code>
///   <para>Defines a typed table, loads the CSV rows and saves the database when the block ends.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeAccess", DefaultParameterSetName = "Live", SupportsShouldProcess = true)]
[OutputType(typeof(AccessDocument), typeof(FileInfo))]
public sealed class NewOfficeAccessCommand : OfficeNewLifecycleCmdlet<AccessDocument> {
    /// <summary>Permit replacement of the associated destination.</summary>
    [Parameter]
    public SwitchParameter Force { get; set; }

    /// <summary>Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.</summary>
    [Parameter(ParameterSetName = "Content"), OfficeOptionsTransformation(typeof(AccessSaveOptions)), ValidateNotNull]
    public AccessSaveOptions? SaveOptions { get; set; }
    /// <summary>Database title.</summary>
    [Parameter]
    public string? Title { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        RunDocument(Path, true, Force, path => {
            var options = new AccessCreateOptions { DatabaseTitle = Title,
                Format = path != null && System.IO.Path.GetExtension(path).Equals(".mdb", StringComparison.OrdinalIgnoreCase) ? AccessFileFormat.Mdb : AccessFileFormat.Accdb };
            return path == null ? AccessDocument.Create(options) : AccessDocument.Create(path, options);
        }, (document, path, allowLoss) => {
            var options = SaveOptions?.Clone() ?? new AccessSaveOptions();
            options.LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
            options.FileConflict = OfficeFileConflictPolicy.Replace;
            return document.Save(path, options);
        }, saveOptions: SaveOptions);
    }
    /// <inheritdoc />
    protected override void InvokeContent(AccessDocument document) {
        using (OfficeDocumentContext.Push(document)) Content!.InvokeReturnAsIs();
    }
}
