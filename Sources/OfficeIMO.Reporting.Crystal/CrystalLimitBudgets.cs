using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

// Crystal buffers are arrays, so byte budgets above the array limit are capped there.
internal static class CrystalLimitBudgets {
    internal static int InputByteBudget(this LegacyImportLimits limits) => (int)Math.Min(int.MaxValue, limits.MaxInputBytes);
    internal static int ResourceByteBudget(this LegacyImportLimits limits) => (int)Math.Min(int.MaxValue, limits.MaxResourceBytes);
}
