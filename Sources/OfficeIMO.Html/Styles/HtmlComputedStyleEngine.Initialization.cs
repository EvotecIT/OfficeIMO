namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    // One short table exercises the provider's CSS grammar, shorthand expansion, selectors and inheritance.
    private const string InitializationSample =
        "<style>body{font:10pt/1.4 sans-serif;color:#000;margin:0}td,th{border:1pt solid #000;padding:2pt 4pt;background:#fff}"
        + "tr:nth-child(even) td{text-align:right}@page{margin:10mm}</style><table class=\"a\"><tr><th>A<tr><td>B</table>";
    private static int _initializationStarted;

    /// <summary>
    /// Starts preparing the style engine on another thread the first time a process asks, or returns null. The CSS
    /// provider's grammar tables and the engine's own code take a large share of a first conversion, so a caller
    /// with other start-up work runs both together and then waits with <see cref="CompleteInitialization"/>.
    /// </summary>
    internal static Task? BeginInitialization() {
        if (Environment.ProcessorCount < 2 || Interlocked.Exchange(ref _initializationStarted, 1) != 0) return null;
        return Task.Run(static () => {
            using AngleSharp.Html.Dom.IHtmlDocument sample = HtmlDocumentParser.ParseDocument(InitializationSample);
            Compute(sample);
        });
    }

    /// <summary>Waits for <see cref="BeginInitialization"/>. A failure is left for the conversion itself to meet and report.</summary>
    internal static void CompleteInitialization(Task? initialization) {
        try {
            initialization?.Wait();
        } catch (AggregateException) { }
    }
}
