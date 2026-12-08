using Xunit;

namespace OfficeIMO.Tests {
    internal sealed class OfficeSaveComFactAttribute : FactAttribute {
        internal const string EnvironmentVariable = "OFFICEIMO_RUN_OFFICE_SAVE_COM_VALIDATION";

        public OfficeSaveComFactAttribute() {
            string? value = Environment.GetEnvironmentVariable(EnvironmentVariable);
            if (!string.Equals(value, "1", StringComparison.Ordinal)
                && !string.Equals(value, "true", StringComparison.OrdinalIgnoreCase)) {
                Skip = "Set " + EnvironmentVariable + "=1 to open OfficeIMO-saved documents in desktop Microsoft Office.";
            }
        }
    }
}
