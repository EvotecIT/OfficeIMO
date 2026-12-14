using System.Management.Automation;

namespace PSWriteOffice.Cmdlets.Notebook;

internal static class NotebookPosition {
    /// <summary>Returns the item at a position that counts from 1.</summary>
    internal static T Get<T>(IReadOnlyList<T> items, int position, string parameter, string kind) =>
        position >= 1 && position <= items.Count ? items[position - 1]
            : throw new PSArgumentOutOfRangeException(parameter, position, "There is no " + kind + " at position " + position + ". Positions run from 1 to " + items.Count + ".");
}
