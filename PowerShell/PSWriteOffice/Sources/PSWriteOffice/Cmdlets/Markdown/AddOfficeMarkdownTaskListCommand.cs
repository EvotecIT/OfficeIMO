using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown task list.</summary>
/// <example>
///   <summary>Add a release checklist.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeMarkdown -Path .\ReleaseChecklist.md {
///     Add-OfficeMarkdownHeading -Level 1 -Text 'Release checklist'
///     Add-OfficeMarkdownTaskList -Items 'Generate examples', 'Refresh docs', 'Validate artifacts', 'Publish release' -Completed 1, 2
/// }</code>
///   <para>Appends an unordered task list and marks the first two items as completed.</para>
/// </example>
/// <example>
///   <summary>Track a migration from a CSV.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$steps = @(Import-OfficeCsv -Path .\Data\Migration-Steps.csv)
/// $done = for ($i = 0; $i -lt $steps.Count; $i++) {
///     if ($steps[$i].Status -eq 'Done') { $i + 1 }
/// }
/// New-OfficeMarkdown -Path .\Reports\Migration-Checklist.md -Force {
///     MarkdownHeading 'Mailbox migration checklist'
///     MarkdownTaskList -Items $steps.Step -Completed $done
/// }</code>
///   <para>Checks off every step whose status is Done in the tracking file.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownTaskList", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownTaskList") ]
public sealed class AddOfficeMarkdownTaskListCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Task text entries to include in the checklist.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string[] Items { get; set; } = Array.Empty<string>();

    /// <summary>Numbers of the items that should be marked complete, starting at 1.</summary>
    [Parameter]
    public int[] Completed { get; set; } = Array.Empty<int>();

    /// <summary>Mark every task as completed.</summary>
    [Parameter]
    public SwitchParameter AllCompleted { get; set; }

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        var items = NormalizeItems(Items);
        if (items.Count == 0)
        {
            throw new PSArgumentException("Provide at least one task item.", nameof(Items));
        }

        var completed = BuildCompletedSet(items.Count);
        doc.AddList(builder =>
        {
            for (var i = 0; i < items.Count; i++)
            {
                builder.ItemTask(items[i], completed.Contains(i));
            }
        });

        if (PassThru.IsPresent)
        {
            created!.Write(this, doc);
        }
    }

    private HashSet<int> BuildCompletedSet(int itemCount)
    {
        if (AllCompleted.IsPresent)
        {
            return Enumerable.Range(0, itemCount).ToHashSet();
        }

        var completed = new HashSet<int>();
        foreach (var index in Completed ?? Array.Empty<int>())
        {
            if (index < 1 || index > itemCount)
            {
                throw new PSArgumentOutOfRangeException(nameof(Completed), index, "Completed item numbers start at 1 and end at the number of items.");
            }

            completed.Add(index - 1);
        }

        return completed;
    }

    private static List<string> NormalizeItems(IEnumerable<string>? items)
    {
        return items == null
            ? new List<string>()
            : items.Select(item => item?.Trim())
                .Where(item => !string.IsNullOrWhiteSpace(item))
                .Cast<string>()
                .ToList();
    }

    private MarkdownDocument ResolveDocument()
    {
        if (ParameterSetName == ParameterSetDocument)
        {
            return Document ?? throw new PSArgumentException("Provide a Markdown document.");
        }

        return MarkdownDslContext.Require(this).Document;
    }
}
