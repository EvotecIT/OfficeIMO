using System.Management.Automation;
using System.Reflection;

namespace PSWriteOffice.Tests;

/// <summary>Rules every PSWriteOffice command follows, read from the same metadata PowerShell binds with.</summary>
public sealed class CmdletSurfaceContractTests {
    private const string AllSets = "__AllParameterSets";

    private static readonly (string Name, Type Type, CommandMetadata Metadata)[] Commands = typeof(PSWriteOffice.Foundation.OfficeCmdlet).Assembly
        .GetTypes()
        .Where(type => !type.IsAbstract && type.GetCustomAttribute<CmdletAttribute>() != null)
        .Select(type => {
            var cmdlet = type.GetCustomAttribute<CmdletAttribute>()!;
            return (cmdlet.VerbName + "-" + cmdlet.NounName, type, new CommandMetadata(type));
        })
        .OrderBy(command => command.Item1, StringComparer.Ordinal)
        .ToArray();

    /// <summary>
    /// Positional arguments bind before pipeline input, so a piped parameter at Position 0 takes the argument meant for the
    /// next positional parameter: <c>$doc | Update-OfficeWordText a b</c> would bind 'a' to the document. Positional data
    /// followed only by a content block is allowed when the data is untyped, because a block can't bind to it from the pipeline.
    /// </summary>
    [Fact]
    public void PipedParametersDoNotTakePositionZeroFromAnotherPositionalParameter() {
        var failures = new List<string>();
        foreach (var (name, _, metadata) in Commands) {
            foreach (string set in SetNames(metadata)) {
                var positional = InSet(metadata, set).Where(entry => entry.Set.Position >= 0).ToArray();
                foreach (var piped in positional.Where(entry => entry.Set.Position == 0 && entry.Set.ValueFromPipeline)) {
                    var others = positional.Where(entry => entry.Parameter.Name != piped.Parameter.Name).ToArray();
                    if (others.Length == 0) continue;
                    bool trailingBlock = IsUntyped(piped.Parameter.ParameterType)
                        && others.All(entry => entry.Parameter.ParameterType == typeof(ScriptBlock));
                    if (!trailingBlock)
                        failures.Add(name + " [" + set + "]: -" + piped.Parameter.Name + " is piped at Position 0 before -"
                            + string.Join(", -", others.Select(entry => entry.Parameter.Name)));
                }
            }
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }

    /// <summary>
    /// A script block passed by position to a parameter that also takes typed pipeline input is evaluated once per piped object
    /// instead of binding to the block parameter, so <c>Get-Item x.docx | Open-OfficeWord { }</c> would read the block as a path.
    /// </summary>
    [Fact]
    public void PositionalScriptBlocksNeverShareAPositionWithTypedPipelineInput() {
        var failures = new List<string>();
        foreach (var (name, _, metadata) in Commands) {
            var entries = SetNames(metadata).SelectMany(set => InSet(metadata, set)).Where(entry => entry.Set.Position >= 0).ToArray();
            foreach (var block in entries.Where(entry => entry.Parameter.ParameterType == typeof(ScriptBlock))) {
                foreach (var piped in entries.Where(entry => entry.Set.ValueFromPipeline && entry.Set.Position == block.Set.Position
                             && entry.Parameter.ParameterType != typeof(ScriptBlock) && !IsUntyped(entry.Parameter.ParameterType)))
                    failures.Add(name + ": -" + block.Parameter.Name + " and piped -" + piped.Parameter.Name + " share Position " + block.Set.Position);
            }
        }
        Assert.True(failures.Count == 0, string.Join(Environment.NewLine, failures.Distinct()));
    }

    [Fact]
    public void RemoveAndClearCommandsSupportShouldProcess() {
        string[] missing = Commands
            .Where(command => command.Name.StartsWith("Remove-", StringComparison.Ordinal) || command.Name.StartsWith("Clear-", StringComparison.Ordinal))
            .Where(command => !command.Metadata.SupportsShouldProcess)
            .Select(command => command.Name).ToArray();
        Assert.True(missing.Length == 0, "Missing SupportsShouldProcess: " + string.Join(", ", missing));
    }

    /// <summary>Close only releases an in-memory document, so no Close command asks for confirmation.</summary>
    [Fact]
    public void CloseCommandsDoNotAskForConfirmation() {
        string[] confirming = Commands.Where(command => command.Name.StartsWith("Close-", StringComparison.Ordinal) && command.Metadata.SupportsShouldProcess)
            .Select(command => command.Name).ToArray();
        Assert.True(confirming.Length == 0, "Close commands with SupportsShouldProcess: " + string.Join(", ", confirming));
    }

    /// <summary>
    /// A command that writes a file the caller names can be told not to replace an existing one. The exceptions write a new
    /// file or folder every time, or never write locally.
    /// </summary>
    [Fact]
    public void FileWritingCommandsOfferNoClobber() {
        var neverReplace = new HashSet<string>(StringComparer.Ordinal) {
            "Convert-OfficeEmailStore",       // writes a new migration folder and refuses an existing one
            "Expand-OfficeArchive",           // refuses a non-empty folder unless the options' FileConflict merges into it
            "Get-OfficeEmailMigrationPlan",   // plans a migration folder without writing it
            "New-OfficeZstandardDictionary",  // refuses an existing file unless -Force
            "Send-OfficePrintJob",            // -OutputPath names a new print-to-file target
            "Test-OfficePrintJob",            // validates a print job without writing it
        };
        string[] missing = Commands
            .Where(command => command.Name.StartsWith("Save-", StringComparison.Ordinal)
                || command.Metadata.Parameters.ContainsKey("OutputPath") || command.Metadata.Parameters.ContainsKey("OutputDirectory"))
            .Where(command => !neverReplace.Contains(command.Name) && !command.Metadata.Parameters.ContainsKey("NoClobber"))
            .Select(command => command.Name).ToArray();
        Assert.True(missing.Length == 0, "Missing -NoClobber: " + string.Join(", ", missing));
    }

    private static IEnumerable<string> SetNames(CommandMetadata metadata) {
        var sets = metadata.Parameters.Values.SelectMany(parameter => parameter.ParameterSets.Keys).Where(set => set != AllSets).Distinct().ToArray();
        return sets.Length == 0 ? new[] { AllSets } : sets;
    }

    private static IEnumerable<(ParameterMetadata Parameter, ParameterSetMetadata Set)> InSet(CommandMetadata metadata, string set) {
        foreach (var parameter in metadata.Parameters.Values) {
            if (parameter.ParameterSets.TryGetValue(set, out var own)) yield return (parameter, own);
            else if (parameter.ParameterSets.TryGetValue(AllSets, out var shared)) yield return (parameter, shared);
        }
    }

    private static bool IsUntyped(Type type) => type == typeof(object) || type == typeof(object[]) || type == typeof(PSObject);
}
