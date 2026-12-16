using System.Collections;
using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Adds a Markdown definition list.</summary>
/// <example>
///   <summary>Add term/definition pairs.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>MarkdownDefinitionList -Definition @{ SLA = 'Service level agreement'; SLO = 'Service level objective' }</code>
///   <para>Appends a definition list built from the provided pairs.</para>
/// </example>
/// <example>
///   <summary>Write a glossary in a fixed order.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$terms = [ordered]@{
///     SLA = 'Service level agreement: the availability we commit to customers.'
///     SLO = 'Service level objective: the internal target that protects the SLA.'
///     MTTR = 'Mean time to restore: the average time from incident start to recovery.'
/// }
/// New-OfficeMarkdown -Path .\Docs\Glossary.md {
///     MarkdownHeading 'Glossary'
///     MarkdownDefinitionList -Definition $terms
/// }</code>
///   <para>An ordered dictionary keeps the terms in the order they are written.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeMarkdownDefinitionList", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(IMarkdownBlock))]
[Alias("MarkdownDefinitionList") ]
public sealed class AddOfficeMarkdownDefinitionListCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>Markdown document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public MarkdownDocument Document { get; set; } = null!;

    /// <summary>Dictionary of term/definition pairs to render.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public IDictionary Definition { get; set; } = new Hashtable();

    /// <summary>Return the block this command added.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var doc = ResolveDocument();
        var created = MarkdownCreatedBlocks.Track(doc, PassThru.IsPresent);
        var pairs = NormalizePairs(Definition);
        if (pairs.Count == 0)
        {
            throw new PSArgumentException("Provide at least one term/definition pair.", nameof(Definition));
        }

        doc.AddDefinitionList(builder =>
        {
            foreach (var pair in pairs)
            {
                builder.Item(pair.Key, pair.Value);
            }
        });

        if (PassThru.IsPresent)
        {
            created!.Write(this, doc);
        }
    }

    private static List<KeyValuePair<string, string>> NormalizePairs(IDictionary? definition)
    {
        var pairs = new List<KeyValuePair<string, string>>();
        if (definition == null)
        {
            return pairs;
        }

        foreach (DictionaryEntry entry in definition)
        {
            var term = entry.Key?.ToString()?.Trim();
            var body = entry.Value?.ToString()?.Trim();
            if (string.IsNullOrWhiteSpace(term) || string.IsNullOrWhiteSpace(body))
            {
                continue;
            }

            pairs.Add(new KeyValuePair<string, string>(term!, body!));
        }

        return pairs;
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
