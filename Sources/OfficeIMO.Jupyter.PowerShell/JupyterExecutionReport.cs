namespace OfficeIMO.Jupyter.PowerShell;

/// <summary>The observed outcome of an attempted PowerShell notebook cell.</summary>
public enum JupyterCellExecutionStatus {
    /// <summary>The PowerShell pipeline completed without errors.</summary>
    Succeeded,

    /// <summary>The PowerShell pipeline reported an error.</summary>
    Failed,

    /// <summary>The cell exceeded its deadline and the session ended.</summary>
    TimedOut,

    /// <summary>The PowerShell worker ended unexpectedly.</summary>
    SessionEnded
}

/// <summary>Execution evidence for one attempted notebook code cell.</summary>
public sealed class JupyterCellExecutionResult {
    internal JupyterCellExecutionResult(int cellIndex, JupyterCell cell, int executionCount,
        JupyterCellExecutionStatus status, bool outputTruncated) {
        CellIndex = cellIndex;
        CellId = cell.Id;
        ExecutionCount = executionCount;
        Status = status;
        OutputTruncated = outputTruncated;
    }

    /// <summary>Gets the zero-based position of the cell in <see cref="JupyterDocument.Cells"/>.</summary>
    public int CellIndex { get; }

    /// <summary>Gets the position of the cell counted from 1, as the PowerShell commands take it.</summary>
    public int CellNumber => CellIndex + 1;

    /// <summary>Gets the cell's notebook identifier.</summary>
    public string CellId { get; }

    /// <summary>Gets the execution count assigned by this session.</summary>
    public int ExecutionCount { get; }

    /// <summary>Gets the result of executing the cell.</summary>
    public JupyterCellExecutionStatus Status { get; }

    /// <summary>Gets whether the worker omitted output under the configured limits.</summary>
    public bool OutputTruncated { get; }
}

/// <summary>One output saved to a notebook cell during execution.</summary>
public sealed class JupyterExecutionEvent {
    internal JupyterExecutionEvent(int cellIndex, string cellId, int executionCount, JupyterOutput output) {
        CellIndex = cellIndex;
        CellId = cellId;
        ExecutionCount = executionCount;
        Output = output;
    }

    /// <summary>Gets the zero-based position of the cell producing output.</summary>
    public int CellIndex { get; }

    /// <summary>Gets the position of the cell producing output counted from 1, as the PowerShell commands take it.</summary>
    public int CellNumber => CellIndex + 1;

    /// <summary>Gets the notebook identifier of the cell producing output.</summary>
    public string CellId { get; }

    /// <summary>Gets the current execution count of the producing cell.</summary>
    public int ExecutionCount { get; }

    /// <summary>Gets the output appended to the producing cell.</summary>
    public JupyterOutput Output { get; }
}

/// <summary>Reports an explicit notebook execution.</summary>
public sealed class JupyterExecutionReport {
    internal JupyterExecutionReport(JupyterDocument notebook, List<JupyterCellExecutionResult> cells, List<int> skippedCellIndices) {
        Notebook = notebook;
        Cells = cells.AsReadOnly();
        SkippedCellIndices = skippedCellIndices.AsReadOnly();
    }

    /// <summary>Gets the caller-owned notebook with the outputs of attempted cells.</summary>
    public JupyterDocument Notebook { get; }

    /// <summary>Gets the cells that ran, in notebook order.</summary>
    public IReadOnlyList<JupyterCellExecutionResult> Cells { get; }

    /// <summary>Gets the selected Markdown, raw, or other-language cells that were skipped.</summary>
    public IReadOnlyList<int> SkippedCellIndices { get; }

    /// <summary>Gets whether every attempted cell finished without a PowerShell error or interruption.</summary>
    public bool Succeeded => Cells.All(static cell => cell.Status == JupyterCellExecutionStatus.Succeeded);
}
