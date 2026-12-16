using System.Management.Automation;
using OfficeIMO.Epub;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Saves a native EPUB publication, rejecting loss unless explicitly allowed.</summary>
/// <para>Save replaces its destination after validation. ReportVariable keeps the native write report.</para>
/// <para>Use -WhatIf to preview writing the EPUB or -Confirm to prompt before writing.</para>
/// <example><summary>Save a live publication to its associated path and inspect the report.</summary>
/// <code>$book | Save-OfficeEpub -ReportVariable report
/// $report.Diagnostics</code></example>
/// <example>
///   <summary>Save an edited, signed book.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$book = Open-OfficeEpub -Path .\Library\Policies.epub
/// Set-OfficeEpubDocumentProperty -Document $book -Title 'Policies 2026'
/// Save-OfficeEpub -Document $book -Path .\Library\Policies-2026.epub -RemoveInvalidatedSignatures -PassThru</code>
///   <para>Removes signatures that the edit invalidated and returns the write report.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeEpub", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeEpubCommand : OfficeSaveCmdlet {
    /// <summary>Live editable publication.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public EpubPublication Document { get; set; } = null!;

    /// <summary>Destination path; omission uses the native publication's associated path.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Save options, or a hashtable of their properties. Parameters given explicitly override them.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(EpubSaveOptions)), ValidateNotNull]
    public EpubSaveOptions? SaveOptions { get; set; }

    /// <summary>Permit reductions reported by the package writer.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <summary>Explicitly remove signatures invalidated by edits. Reported loss still requires AllowLoss.</summary>
    [Parameter]
    public SwitchParameter RemoveInvalidatedSignatures { get; set; }

    /// <summary>Maximum compressed output size. Defaults to 128 MiB.</summary>
    [Parameter, ValidateRange(1L, int.MaxValue)]
    public long? MaxOutputBytes { get; set; }

    /// <summary>Reader profile for EPUB output. Kobo requires a .kepub.epub path.</summary>
    [Parameter]
    public EpubReaderProfile? ReaderProfile { get; set; }

    /// <summary>Convert supported raster pixels to grayscale with an e-ink EPUB profile.</summary>
    [Parameter]
    public SwitchParameter GrayscaleImages { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string? destination = Path ?? Document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            InvalidArgument(new PSArgumentException("Supply Path when the publication has no associated destination."), Document);
            return;
        }
        destination = ResolveOutputPath(destination!);
        var options = SaveOptions?.Clone() ?? new EpubSaveOptions { MaxOutputBytes = 134217728 };
        if (RemoveInvalidatedSignatures.IsPresent) options.RemoveInvalidatedSignatures = true;
        if (MaxOutputBytes.HasValue) options.MaxOutputBytes = MaxOutputBytes.Value;
        if (ReaderProfile.HasValue) options.ReaderProfile = ReaderProfile.Value;
        if (GrayscaleImages.IsPresent) options.GrayscaleImages = true;
        ApplySavePolicies(options, SaveOptions);
        EpubSaveOptions.ValidateReaderOutputPath(destination, options.ReaderProfile);
        SaveDocument(destination, "Save EPUB publication", () => Document.Save(destination, options));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);
}
