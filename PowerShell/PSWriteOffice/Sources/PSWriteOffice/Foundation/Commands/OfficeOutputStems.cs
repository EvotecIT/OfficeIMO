using System.Management.Automation;
using OfficeIMO;

namespace PSWriteOffice.Foundation;

/// <summary>
/// File-name stems for a command that writes several numbered files per input. Two inputs of one run never share a stem: the run is
/// refused before it writes, or renames number the whole set, as in "report (1)-1.pdf" and "report (1)-2.pdf".
/// </summary>
internal sealed class OfficeOutputStems(string directory, bool rename) {
    private const string Extension = ".stem";
    private readonly OfficeOutputNameClaims _claims = new(rename);

    /// <summary>Claims the stem an input prefers and returns the one it gets.</summary>
    internal string Claim(string input, string stem) {
        string claimed = _claims.Claim(input, Full(stem), out string? owner);
        return owner == null || rename ? Name(claimed) : throw new PSArgumentException(OfficeOutputNameClaims.Conflict(owner, input,
            Path.Combine(directory, stem + "-*"), "Nothing was written. Use AutoRename to number them, or write them to separate folders."));
    }

    /// <summary>The files an input writes. When renaming, a stem with an existing file is passed over for the next number.</summary>
    internal string[] Files(string input, string preferred, string claimed, Func<string, IEnumerable<string>> names) {
        string[] Paths(string stem) => names(stem).Select(name => Path.Combine(directory, name)).ToArray();
        string[] files = Paths(claimed);
        return !rename || !files.Any(Exists) ? files
            : Paths(Name(_claims.Claim(input, Full(preferred), out _, stem => Paths(Name(stem)).Any(Exists))));
    }

    private string Full(string stem) => Path.Combine(directory, stem + Extension);
    private static string Name(string full) => Path.GetFileNameWithoutExtension(full);
    private static bool Exists(string path) => File.Exists(path) || Directory.Exists(path);
}

/// <summary>
/// The output names one run has handed out. Two inputs of a run never share a file: the second one is refused, or gets its own
/// number when the run renames. What a file that existed before the run means is a separate question, answered by FileConflict.
/// </summary>
internal sealed class OfficeOutputNameClaims(bool rename) {
    private readonly Dictionary<string, string> _owners = new(OfficeFile.PathComparer);

    /// <summary>Claims an output for an input and returns the claimed path; <paramref name="owner"/> is the input that already had it.</summary>
    internal string Claim(string input, string output, out string? owner, Func<string, bool>? occupied = null) {
        lock (_owners) {
            bool taken = _owners.TryGetValue(output, out owner);
            string claimed = output;
            if (rename) {
                string stem = Path.Combine(Path.GetDirectoryName(output) ?? string.Empty, Path.GetFileNameWithoutExtension(output)), extension = Path.GetExtension(output);
                for (int number = 1; taken || occupied?.Invoke(claimed) == true; number++) {
                    claimed = stem + " (" + number.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")" + extension;
                    taken = _owners.ContainsKey(claimed);
                }
            } else if (taken) return output;
            _owners[claimed] = input;
            return claimed;
        }
    }

    /// <summary>Names both inputs and the file they share.</summary>
    internal static string Conflict(string first, string second, string output, string advice) =>
        $"'{first}' and '{second}' would both be written to '{output}'. {advice}";
}
