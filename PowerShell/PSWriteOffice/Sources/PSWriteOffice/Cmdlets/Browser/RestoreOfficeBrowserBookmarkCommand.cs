using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.BrowserData;

namespace PSWriteOffice.Cmdlets.Browser;

/// <summary>Puts bookmarks into a browser profile, or makes a file the browser imports.</summary>
/// <para>Chrome, Edge, Brave, Opera, Vivaldi and other Chromium profiles are written directly. The browser must be closed, and its
/// previous file stays in the profile under a new name. Firefox and Safari profiles are never changed: the command writes
/// -ImportFilePath and NextStep in the result says how to import it. The same happens for a
/// Chromium profile whose local bookmarks have an encrypted copy that is more than five minutes newer than the plain file, or that
/// exist only as an encrypted copy. An encrypted copy of only the signed-in account's bookmarks doesn't count.</para>
/// <para>Importing an .html file only ever adds. A file made with -Mode Merge may hold only the bookmarks the browser is missing, so keep
/// the ones it has. To replace them, make the file with -Mode Replace, export the browser's bookmarks as a backup, and only then
/// delete them and import the file.</para>
/// <para>The command asks for confirmation. -WhatIf shows how many items would be added and removed, and -PlanOnly returns them.
/// Neither needs -ImportFilePath.
/// Browser sync can undo a restore or copy it to other devices, so pause sync before -Mode Replace. Only bookmarks are restored.
/// History, passwords, cookies and other data are not.</para>
/// <example><summary>Merge an HTML file into the default Edge profile.</summary>
/// <code>$target = Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault
/// Get-OfficeBrowserBookmark -Path ./bookmarks.html | Restore-OfficeBrowserBookmark -Profile $target</code></example>
/// <example><summary>Preview a replacement from a backup, then run it without a question.</summary>
/// <code>$saved = Get-OfficeBrowserProfile -Path ./old-pc.zip | Where-Object Name -eq 'Work' | Get-OfficeBrowserBookmark
/// $target = Get-OfficeBrowserProfile -Browser Chrome | Where-Object IsDefault
/// ($saved | Restore-OfficeBrowserBookmark -Profile $target -Mode Replace -PlanOnly).Changes.Removed
/// $saved | Restore-OfficeBrowserBookmark -Profile $target -Mode Replace -Confirm:$false</code></example>
/// <example><summary>Make the file Firefox imports.</summary>
/// <code>$target = Get-OfficeBrowserProfile -Browser Firefox | Where-Object IsDefault
/// $result = Get-OfficeBrowserBookmark -Path ./bookmarks.html |
///     Restore-OfficeBrowserBookmark -Profile $target -ImportFilePath ./firefox-import.html
/// $result.NextStep</code></example>
[Cmdlet(VerbsData.Restore, "OfficeBrowserBookmark", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High, DefaultParameterSetName = "Restore")]
[OutputType(typeof(BrowserRestoreReport), ParameterSetName = new[] { "Restore" })]
[OutputType(typeof(BrowserRestorePlan), ParameterSetName = new[] { "Plan" })]
public sealed class RestoreOfficeBrowserBookmarkCommand : OfficeBrowserCmdlet {
    private readonly List<BrowserBookmarks> _documents = new();

    /// <summary>Bookmarks from Get-OfficeBrowserBookmark, from any browser, file or backup. Combine several sets with Merge-OfficeBrowserBookmark.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public BrowserBookmarks Document { get; set; } = null!;

    /// <summary>The profile the bookmarks go to, from Get-OfficeBrowserProfile.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNull]
    public BrowserProfile Profile { get; set; } = null!;

    /// <summary>Merge adds what the profile doesn't have. Replace also removes the other bookmarks of a Chromium profile, except those
    /// the browser keeps for a signed-in account. For Firefox it makes a .jsonlz4 or .json file whose restore
    /// deletes the bookmarks Firefox has. An .html import file only ever adds: keep the browser's bookmarks after Merge, because the
    /// file may not have them. Delete them only for a file made with Replace, and after exporting a backup.</summary>
    [Parameter]
    public BrowserRestoreMode Mode { get; set; } = BrowserRestoreMode.Merge;

    /// <summary>Where to write the file for the browser's own import, when the profile isn't written directly: .html, or .jsonlz4 or .json to replace Firefox bookmarks.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ImportFilePath { get; set; }

    /// <summary>Refuse to replace an existing import file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Refuse the restore when the browser can't hold everything, before anything is written.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <summary>Return the plan and write nothing. Its Changes list what would be added and removed.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Plan")]
    public SwitchParameter PlanOnly { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => _documents.Add(Document);

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_documents.Count == 0) return;
        if (_documents.Count > 1) {
            InvalidArgument(new ArgumentException("A restore takes one set of bookmarks, and " + _documents.Count + " were given. Combine them with Merge-OfficeBrowserBookmark first."), Profile);
        }
        ForItem("browser-restore-failed", Profile, () => {
            var options = new BrowserRestoreOptions {
                Mode = Mode,
                ImportFilePath = ImportFilePath == null ? null : ResolveOutputPath(ImportFilePath),
                FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace,
                LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
            };
            BrowserRestorePlan plan = Profile.PlanRestore(_documents[0], options, Token);
            string label = OfficeBrowserSupport.Label(Profile.Browser, Profile.Name);
            this.WriteFindings(plan.Diagnostics, label);
            if (PlanOnly) {
                WriteObject(plan);
                return;
            }
            bool isImport = plan.Method == BrowserRestoreMethod.ImportFile;
            if (isImport && options.ImportFilePath == null && !IsWhatIf())
                throw new InvalidOperationException("The " + label + " can't be written directly. Use -ImportFilePath to get a file the browser imports.");
            string action = (isImport ? "Write a file with bookmarks for the " : Mode + " bookmarks in the ") + label
                + " (" + plan.Changes.Added.Count + " items to add, " + plan.Changes.Removed.Count + " to remove)";
            if (ShouldProcess(isImport ? options.ImportFilePath ?? "the file you name with -ImportFilePath" : Profile.Path, action)) WriteObject(plan.Apply(Token));
        });
    }

    /// <summary>A preview needs no import file. ShouldProcess would tell only after it had asked for confirmation.</summary>
    private bool IsWhatIf() => MyInvocation.BoundParameters.TryGetValue("WhatIf", out object? value)
        ? LanguagePrimitives.IsTrue(value) : LanguagePrimitives.IsTrue(GetVariableValue("WhatIfPreference"));
}
