using System.Management.Automation;
using OfficeIMO.BrowserData;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Merges several sets of bookmarks into the first one.</summary>
/// <para>The first set gets what it doesn't have yet from each of the others, and is returned. Folders match by name and place. A
/// bookmark whose address is already anywhere in the first set is left out. Nothing is written to a file or a browser. Use -Verbose
/// to see how many bookmarks each set added.</para>
/// <example><summary>Merge two exported files.</summary>
/// <code>Get-OfficeBrowserBookmark -Path ./edge.html, ./chrome.html | Merge-OfficeBrowserBookmark | Export-OfficeBrowserBookmark -Path ./all.html</code></example>
/// <example><summary>Merge all profiles of a backup and list the result.</summary>
/// <code>$all = Get-OfficeBrowserProfile -Path ./old-pc.zip | Get-OfficeBrowserBookmark | Merge-OfficeBrowserBookmark
/// $all.GetBookmarks() | Sort-Object Title | Select-Object Title, Url</code></example>
[Cmdlet(VerbsData.Merge, "OfficeBrowserBookmark")]
[OutputType(typeof(BrowserBookmarks))]
public sealed class MergeOfficeBrowserBookmarkCommand : OfficeCmdlet {
    private BrowserBookmarks? _target;

    /// <summary>Bookmarks from Get-OfficeBrowserBookmark. The first set is changed and returned, the others stay as they are.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true), ValidateNotNullOrEmpty]
    public BrowserBookmarks[] Document { get; set; } = Array.Empty<BrowserBookmarks>();

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (BrowserBookmarks source in Document) {
            if (_target == null) {
                _target = source;
                continue;
            }
            try {
                BrowserBookmarkChanges changes = _target.Merge(source);
                WriteVerbose(changes.Added.OfType<BrowserBookmark>().Count() + " bookmarks added, " + changes.AlreadyPresent.Count + " already there.");
            } catch (Exception error) when (OfficeBrowserSupport.IsItemError(error)) {
                ItemError(error, "browser-bookmarks-not-merged", source);
            }
        }
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_target != null) WriteObject(_target);
    }
}
