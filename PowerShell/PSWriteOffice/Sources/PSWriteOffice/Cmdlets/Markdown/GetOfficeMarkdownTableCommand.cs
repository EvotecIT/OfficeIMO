using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Markdown;
using PSWriteOffice.Services.Markdown;

namespace PSWriteOffice.Cmdlets.Markdown;

/// <summary>Gets Markdown tables from a Markdown document.</summary>
/// <example>
///   <summary>Read tables as PowerShell objects.</summary>
///   <code>Open-OfficeMarkdown -Path .\Report.md | Get-OfficeMarkdownTable -As Object</code>
///   <para>Returns table rows as PowerShell objects using the Markdown header row as property names.</para>
/// </example>
/// <example>
///   <summary>Turn a wiki inventory into a workbook.</summary>
///   <code>Get-OfficeMarkdownTable -Path .\Docs\Inventory.md -As Object |
///     Where-Object Environment -eq 'Production' |
///     Export-OfficeExcel -Path .\Reports\Production-Servers.xlsx -Sheet Servers</code>
///   <para>Reads the server table maintained in Markdown and exports the production rows to Excel.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeMarkdownTable", DefaultParameterSetName = "Document")]
[OutputType(typeof(TableBlock), typeof(PSObject))]
public sealed class GetOfficeMarkdownTableCommand : PSCmdlet {
    private const string ParameterSetDocument = "Document";
    private const string ParameterSetPath = "Path";
    private const string ParameterSetText = "Text";

    /// <summary>Caller-owned document; omission uses the enclosing Markdown document.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = ParameterSetDocument), ValidateNotNull]
    public MarkdownDocument? Document { get; set; }
    /// <summary>Input file with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = ParameterSetPath)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;
    /// <summary>Literal input file, including a FileInfo pipeline.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;
    /// <summary>Markdown source text.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetText), AllowEmptyString]
    public string Text { get; set; } = string.Empty;
    /// <summary>Load options, or a hashtable of their properties.</summary>
    [Parameter(ParameterSetName = ParameterSetPath), Parameter(ParameterSetName = "LiteralPath"), Parameter(ParameterSetName = ParameterSetText), OfficeOptionsTransformation(typeof(MarkdownLoadOptions)), ValidateNotNull]
    public MarkdownLoadOptions? LoadOptions { get; set; }

    /// <summary>Table returns each table block; Object returns each row as a PowerShell object named by the header row.</summary>
    [Parameter]
    public OfficeMarkdownTableOutput As { get; set; } = OfficeMarkdownTableOutput.Table;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = MarkdownDocumentResolver.Resolve(this, ParameterSetName, Document, Path, LiteralPath, Text, LoadOptions);

        foreach (var table in document.DescendantTables()) {
            if (As == OfficeMarkdownTableOutput.Table) {
                WriteObject(table);
                continue;
            }

            foreach (var row in ConvertTableRows(table)) {
                WriteObject(row);
            }
        }
    }

    private static IEnumerable<PSObject> ConvertTableRows(TableBlock table) {
        var columnNames = GetColumnNames(table);

        foreach (var row in table.Rows) {
            var item = new PSObject();
            for (var i = 0; i < columnNames.Count; i++) {
                var value = i < row.Count ? row[i] : string.Empty;
                item.Properties.Add(new PSNoteProperty(columnNames[i], value));
            }

            yield return item;
        }
    }

    private static IReadOnlyList<string> GetColumnNames(TableBlock table) {
        var columnCount = table.Headers.Count;
        foreach (var row in table.Rows) {
            if (row.Count > columnCount) {
                columnCount = row.Count;
            }
        }

        var names = new List<string>(columnCount);
        var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < columnCount; i++) {
            var name = i < table.Headers.Count ? table.Headers[i] : null;
            if (string.IsNullOrWhiteSpace(name)) {
                name = "Column" + (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            }

            var baseName = name!.Trim();
            if (seen.TryGetValue(baseName, out var duplicateCount)) {
                duplicateCount++;
                seen[baseName] = duplicateCount;
                baseName += duplicateCount.ToString(System.Globalization.CultureInfo.InvariantCulture);
            } else {
                seen[baseName] = 1;
            }

            names.Add(baseName);
        }

        return names;
    }
}