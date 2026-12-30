using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

/// <summary>Bounded surface policy shared by CLI and MCP adapters over the reusable workflows.</summary>
internal sealed class PdfWorkflowSettings {
    /// <summary>The most a caller may ask for. The defaults below are lower.</summary>
    internal const int MaximumPages = 100_000;
    /// <summary>The longest array .NET holds; PDFs are read and written in memory.</summary>
    internal const long MaximumBytes = 2_147_483_591;

    internal string? Pages { get; init; }
    internal string? PasswordEnvironmentVariable { get; init; }
    internal bool Overwrite { get; init; }
    internal bool AcknowledgeRasterOutput { get; init; }
    internal int MaxPages { get; init; } = 100;
    internal double Dpi { get; init; } = 150;
    internal long MaximumPixelsPerPage { get; init; } = 25_000_000;
    internal long MaxInputBytes { get; init; } = 256L * 1024 * 1024;
    internal long MaxOutputBytes { get; init; } = 512L * 1024 * 1024;

    internal void Validate() {
        if (MaxPages is < 1 or > MaximumPages) throw new AgentUsageException("maxPages must be from 1 through 100000.");
        if (!double.IsFinite(Dpi) || Dpi is < 36 or > 600) throw new AgentUsageException("dpi must be from 36 through 600.");
        if (MaximumPixelsPerPage is < 1 or > 100_000_000) throw new AgentUsageException("maximumPixelsPerPage must be from 1 through 100000000.");
        if (MaxInputBytes is < 1 or > MaximumBytes) throw new AgentUsageException("maxInputBytes must be from 1 through 2147483591.");
        if (MaxOutputBytes is < 1 or > MaximumBytes) throw new AgentUsageException("maxOutputBytes must be from 1 through 2147483591.");
        _ = Selector();
    }

    internal OfficePageSelector? Selector() {
        if (Pages is null) return null;
        if (string.IsNullOrWhiteSpace(Pages) || Pages.Length > 4096) throw new AgentUsageException("pages must contain 1 through 4096 characters.");
        try { return OfficePageSelector.Parse(Pages); }
        catch (Exception error) when (error is ArgumentException or FormatException or OverflowException) {
            throw new AgentUsageException("Invalid PDF page selection.", error);
        }
    }

    internal OfficeOperationLimits Limits() => new() { MaxInputBytes = MaxInputBytes, MaxOutputBytes = MaxOutputBytes };
    internal OfficeFileConflictPolicy FileConflict => Overwrite ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail;

    internal string? Password() => Password(PasswordEnvironmentVariable, "passwordEnvironmentVariable");

    internal static string? Password(string? name, string option) {
        try { return EnvironmentVariablePassword.Read(name, option); }
        catch (ArgumentException error) { throw new AgentUsageException(error.Message, error); }
    }

    internal static bool IsPasswordEnvironmentVariableName(string name) => EnvironmentVariablePassword.IsValidName(name);
}
