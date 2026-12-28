using System.Text;
using Microsoft.DotNet.Interactive.Documents;
using Microsoft.DotNet.Interactive.Documents.Jupyter;
using Verso.Abstractions;
using Verso.Serializers;

namespace OfficeIMO.Jupyter.Benchmarks.Comparisons;

/// <summary>
/// Each library's own way from the bytes of a notebook to all of its cells, and from the bytes to an edited copy.
/// Microsoft's library and Verso take and return text, so their lanes decode and encode the UTF-8 file. Microsoft's
/// stream methods need a list of kernels and then add kernel names to the metadata of every code cell.
/// </summary>
internal static class NotebookWorkflows {
    internal const string NewSource = "print(\"changed\")";

    internal static List<NotebookCell> ReadOfficeIMO(byte[] file) {
        using JupyterDocument notebook = JupyterDocument.Load(file);
        var cells = new List<NotebookCell>(notebook.Cells.Count);
        foreach (JupyterCell cell in notebook.Cells) {
            cells.Add(new(cell.OriginalKind, cell.Source, Join(cell.Outputs, static output => output.Text)));
        }
        return cells;
    }

    internal static List<NotebookCell> ReadMicrosoft(byte[] file) {
        InteractiveDocument notebook = Notebook.Parse(Encoding.UTF8.GetString(file));
        var cells = new List<NotebookCell>(notebook.Elements.Count);
        foreach (InteractiveDocumentElement cell in notebook.Elements) {
            // The library names the kernel of a cell instead of its kind.
            cells.Add(new(cell.KernelName == "markdown" ? "markdown" : "code", cell.Contents, Join(cell.Outputs, static output => ((TextElement)output).Text)));
        }
        return cells;
    }

    internal static List<NotebookCell> ReadVerso(byte[] file) {
        NotebookModel notebook = new JupyterSerializer().DeserializeAsync(Encoding.UTF8.GetString(file)).GetAwaiter().GetResult();
        var cells = new List<NotebookCell>(notebook.Cells.Count);
        foreach (CellModel cell in notebook.Cells) {
            cells.Add(new(cell.Type, cell.Source, Join(cell.Outputs, static output => output.Content)));
        }
        return cells;
    }

    internal static byte[] EditOfficeIMO(byte[] file, int cell) {
        using JupyterDocument notebook = JupyterDocument.Load(file);
        notebook.Cells[cell].Source = NewSource;
        return notebook.ToBytes();
    }

    internal static byte[] EditMicrosoft(byte[] file, int cell) {
        InteractiveDocument notebook = Notebook.Parse(Encoding.UTF8.GetString(file));
        notebook.Elements[cell].Contents = NewSource;
        return Encoding.UTF8.GetBytes(Notebook.ToJupyterJson(notebook));
    }

    private static string Join<T>(IReadOnlyList<T> outputs, Func<T, string> text) => outputs.Count switch {
        0 => string.Empty,
        1 => text(outputs[0]),
        _ => string.Concat(outputs.Select(text))
    };
}
