namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    // One short table exercises the provider's CSS grammar, shorthand expansion, selectors and inheritance.
    private const string InitializationSample =
        "<style>body{font:10pt/1.4 sans-serif;color:#000;margin:0}td,th{border:1pt solid #000;padding:2pt 4pt;background:#fff}"
        + "tr:nth-child(even) td{text-align:right}@page{margin:10mm}</style><table class=\"a\"><tr><th>A<tr><td>B</table>";
    private static int _initializationStarted;
    private static volatile Task? _initialization;

    /// <summary>
    /// Starts preparing the style engine on another thread the first time a process asks. The CSS provider's grammar
    /// tables and the engine's own code take a large share of a first conversion, so a caller with other start-up
    /// work asks as early as it can and waits with <see cref="CompleteInitialization"/> before it needs styles.
    /// </summary>
    internal static void BeginInitialization() {
        if (Environment.ProcessorCount < 2 || Interlocked.Exchange(ref _initializationStarted, 1) != 0) return;
        _initialization = Task.Run(static () => {
            using AngleSharp.Html.Dom.IHtmlDocument sample = HtmlDocumentParser.ParseDocument(InitializationSample);
            Compute(sample);
        });
    }

    /// <summary>
    /// Waits for a preparation that <see cref="BeginInitialization"/> started and that is still running. A failure is
    /// left for the conversion itself to meet and report.
    /// </summary>
    internal static void CompleteInitialization() {
        Task? initialization = _initialization;
        if (initialization == null) return;
        try {
            initialization.Wait();
        } catch (AggregateException) { }
        _initialization = null;
    }
}
