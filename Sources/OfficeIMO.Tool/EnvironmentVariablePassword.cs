namespace OfficeIMO.Tool;

internal static class EnvironmentVariablePassword {
    internal static bool IsValidName(string name) => name.Length is >= 1 and <= 128 &&
        name.All(character => char.IsAsciiLetterOrDigit(character) || character == '_');

    internal static string? Read(string? name, string option, bool allowEmpty = false) {
        if (name is null) return null;
        if (!IsValidName(name))
            throw new ArgumentException(option + " must be a simple environment-variable name.");
        string? password = Environment.GetEnvironmentVariable(name);
        if (password is null || (!allowEmpty && password.Length == 0))
            throw new ArgumentException(allowEmpty
                ? "The selected password environment variable is missing."
                : "The selected password environment variable is missing or empty.");
        return password;
    }
}
