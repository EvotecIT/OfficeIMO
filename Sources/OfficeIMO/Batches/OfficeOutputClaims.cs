using OfficeIMO.Internal;

namespace OfficeIMO;

/// <summary>
/// The output names one run has handed out. Two inputs of a run never share a file: the second one is refused, or gets its own
/// number when the run renames. What a file that existed before the run means is a separate question, answered by FileConflict.
/// </summary>
internal sealed class OfficeOutputClaims(bool rename) {
    private readonly Dictionary<string, string> _owners = new(StringComparer.Ordinal);

    /// <summary>Claims an output for an input.</summary>
    /// <param name="input">Input shown in a refusal.</param>
    /// <param name="output">Preferred full output path.</param>
    /// <param name="owner">The input that already claimed <paramref name="output"/>, or null.</param>
    /// <param name="occupied">Whether an existing file keeps a name from being used when the run renames.</param>
    /// <returns>The claimed path. It is <paramref name="output"/> unless the run renames.</returns>
    internal string Claim(string input, string output, out string? owner, Func<string, bool>? occupied = null) {
        lock (_owners) {
            bool taken = _owners.TryGetValue(OfficePathIdentity.NormalizeDirectoryEntry(output), out owner);
            string claimed = output;
            if (rename) {
                string stem = Path.Combine(Path.GetDirectoryName(output) ?? string.Empty, Path.GetFileNameWithoutExtension(output)), extension = Path.GetExtension(output);
                for (int number = 1; taken || occupied?.Invoke(claimed) == true; number++) {
                    claimed = stem + " (" + number.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")" + extension;
                    taken = _owners.ContainsKey(OfficePathIdentity.NormalizeDirectoryEntry(claimed));
                }
            } else if (taken) return output;
            _owners[OfficePathIdentity.NormalizeDirectoryEntry(claimed)] = input;
            return claimed;
        }
    }

    /// <summary>Names both inputs and the file they share.</summary>
    internal static string Conflict(string first, string second, string output, string advice) =>
        $"'{first}' and '{second}' would both be written to '{output}'. {advice}";
}
