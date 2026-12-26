using System.Management.Automation;
using System.Threading;
using OfficeIMO;
using OfficeIMO.BrowserData;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Writes bookmarks to an HTML, JSON, Firefox backup, CSV, Markdown or OPML file.</summary>
/// <para>The file extension picks the format: .html, .json, .jsonlz4, .csv, .md or .opml. Every browser can import the HTML file. What
/// the format can't hold is named in a warning and in the report of -ReportVariable. To write into a browser's profile, use
/// Restore-OfficeBrowserBookmark.</para>
/// <example><summary>Convert a browser's own Bookmarks file to HTML.</summary>
/// <code>Get-OfficeBrowserBookmark -Path ./Bookmarks | Export-OfficeBrowserBookmark -Path ./bookmarks.html</code></example>
/// <example><summary>Write a list for Excel and keep the report.</summary>
/// <code>Get-OfficeBrowserBookmark -Path ./bookmarks.html | Export-OfficeBrowserBookmark -Path ./bookmarks.csv -NoClobber -ReportVariable report
/// $report.Diagnostics</code></example>
[Cmdlet(VerbsData.Export, "OfficeBrowserBookmark", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficeBrowserBookmarkCommand : OfficeSaveCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<BrowserBookmarks> _documents = new();

    /// <summary>Bookmarks from Get-OfficeBrowserBookmark. One file takes one set. Combine several with Merge-OfficeBrowserBookmark.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public BrowserBookmarks Document { get; set; } = null!;

    /// <summary>The file to write.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>The format to write. Needed only to choose between ChromiumJson and FirefoxJson for a .json file. Without it, bookmarks read from a Chromium browser stay in its format.</summary>
    [Parameter]
    public BrowserBookmarkFormat? Format { get; set; }

    /// <summary>Refuse the export when the format can't hold everything, before a file is written.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => _documents.Add(Document);

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_documents.Count == 0) return;
        if (_documents.Count > 1) {
            InvalidArgument(new ArgumentException("One file takes one set of bookmarks, and " + _documents.Count + " were given. Combine them with Merge-OfficeBrowserBookmark first."), Path);
        }
        string destination = ResolveOutputPath(Path);
        SaveDocument(destination, "Export bookmarks", () => _documents[0].Save(destination, new BrowserBookmarksSaveOptions {
            Format = Format,
            LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report,
            FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace
        }, _stop.Token));
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();

    /// <summary>Releases the cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
