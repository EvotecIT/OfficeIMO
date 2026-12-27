using System.Text.Json;
using HtmlTinkerX;
using Microsoft.Playwright;

if (args.Length is < 1 or > 2 || !Uri.TryCreate(args[0], UriKind.Absolute, out var origin)
    || !origin.IsLoopback || origin.Scheme != Uri.UriSchemeHttp) {
    throw new ArgumentException("Usage: WebsiteBrowserContract <loopback-http-origin> [evidence-directory]");
}

using var deadline = new CancellationTokenSource(TimeSpan.FromMinutes(5));
await using var browser = await HtmlBrowser.OpenSessionAsync("about:blank", new HtmlBrowserLaunchOptions {
    Headless = true,
    ChromiumSandbox = false,
    LoadState = HtmlBrowserLoadState.DomContentLoaded,
    Timeout = 30000,
    ViewportWidth = 1365,
    ViewportHeight = 900
}, deadline.Token);

var errors = new System.Collections.Concurrent.ConcurrentQueue<string>();
browser.Page.PageError += (_, message) => errors.Enqueue(message);
try {
    // The per-area index the build writes beside the pages says which comparisons each area declares.
    using var http = new HttpClient { BaseAddress = origin };
    using var index = JsonDocument.Parse(await http.GetStringAsync("/data/benchmarks/index.json"));
    var areas = index.RootElement.GetProperty("areas").EnumerateArray().Select(area => area.GetProperty("id").GetString()!).ToArray();
    if (areas.Length == 0) throw new InvalidOperationException("The benchmark index lists no areas.");
    await OpenAsync("/benchmarks/");
    await CheckLayoutAsync("main");

    // Choosing a library changes the results and the address, and the main page and the format page agree on the count.
    var library = await browser.Page.EvaluateAsync<string>("() => document.querySelector('select[name=against]').options[1].value");
    await browser.Page.Locator("select[name=against]").SelectOptionAsync(library);
    var format = browser.Page.Locator("[data-bench-format]:not([hidden])").First;
    var expected = await CountsAsync(format);
    var link = await format.Locator("a").First.GetAttributeAsync("href");
    if (!browser.Page.Url.Contains("against=", StringComparison.Ordinal) || link?.Contains("against=", StringComparison.Ordinal) != true) {
        throw new InvalidOperationException("The chosen library is missing from the address or from the format link.");
    }
    await OpenAsync(link);
    var actual = await CountsAsync(browser.Page.Locator(".imo-bm-answer"));
    var visible = await browser.Page.Locator(".imo-bm-run > summary > [data-against]:visible").CountAsync();
    if (actual != expected || visible == 0
        || visible != await browser.Page.Locator($".imo-bm-run > summary > [data-against=\"{library}\"]:visible").CountAsync()) {
        throw new InvalidOperationException($"{link} shows {actual} in {visible} answers; the main page says {expected}.");
    }

    // The list of libraries on a format page sets the same choice: a second click clears it, a third brings it back.
    var entry = browser.Page.Locator($"[data-bench-library=\"{library}\"]");
    await entry.Locator("a").ClickAsync();
    if (browser.Page.Url.Contains("against=", StringComparison.Ordinal)) throw new InvalidOperationException("The library list does not clear its choice.");
    await entry.Locator("a").ClickAsync();
    if (await CountsAsync(entry) != expected || await CountsAsync(browser.Page.Locator(".imo-bm-answer")) != expected) {
        throw new InvalidOperationException($"The library list disagrees with the results against {library}.");
    }

    // A link to one comparison shows it even when the address hides it, and a link to an unpublished one opens its list.
    foreach (var id in areas) {
        await OpenAsync($"/benchmarks/{id}/");
        await CheckLayoutAsync(id);
        foreach (var selector in new[] { ".imo-bm-card", ".imo-bm-unpublished li" }) {
            var targets = browser.Page.Locator(selector);
            if (await targets.CountAsync() == 0) continue;
            var target = await targets.Last.GetAttributeAsync("id");
            await OpenAsync($"/benchmarks/{id}/?task=none&platform=windows#{target}");
            if (!await browser.Page.Locator($"[id=\"{target}\"]").IsVisibleAsync()) {
                throw new InvalidOperationException($"/benchmarks/{id}/#{target} does not show the comparison.");
            }
        }
    }
    if (!errors.IsEmpty) throw new InvalidOperationException("The benchmark pages raised script errors.");
    Console.WriteLine($"Benchmark main page, filters and {areas.Length} area pages verified at desktop and phone width.");
} catch (Exception error) {
    Console.Error.WriteLine($"Benchmark browser contract failed at {browser.Page.Url}: {error.Message}");
    foreach (var message in errors) Console.Error.WriteLine($"Page error: {message}");
    try { await CaptureAsync("failure"); }
    catch (Exception captureError) { Console.Error.WriteLine($"Failure capture: {captureError.Message}"); }
    return 1;
}
return 0;

static async Task<string> CountsAsync(ILocator scope) =>
    string.Join('/', await scope.Locator("[data-count]").AllTextContentsAsync());

async Task OpenAsync(string path) {
    await browser.Page.SetViewportSizeAsync(1365, 900);
    // A change of only the fragment would keep the loaded page.
    await browser.Page.GotoAsync("about:blank");
    await browser.Page.GotoAsync(new Uri(origin, path).AbsoluteUri, new PageGotoOptions {
        WaitUntil = WaitUntilState.DOMContentLoaded,
        Timeout = 30000
    });
}

// No page may scroll sideways; wide result tables scroll inside their own container.
async Task CheckLayoutAsync(string name) {
    foreach (var (width, height, label) in new[] { (1365, 900, "desktop"), (390, 844, "phone") }) {
        await browser.Page.SetViewportSizeAsync(width, height);
        var overflow = await browser.Page.EvaluateAsync<int>(
            "() => document.documentElement.scrollWidth - document.documentElement.clientWidth");
        if (overflow > 1) {
            throw new InvalidOperationException($"{browser.Page.Url} scrolls sideways by {overflow}px at {label} width.");
        }
        foreach (var scheme in new[] { ColorScheme.Light, ColorScheme.Dark }) {
            await browser.Page.EmulateMediaAsync(new PageEmulateMediaOptions { ColorScheme = scheme });
            await browser.Page.EvaluateAsync("theme => document.documentElement.setAttribute('data-theme', theme)",
                scheme == ColorScheme.Dark ? "dark" : "light");
            // Links fade between theme colours; capture after the transition.
            await browser.Page.WaitForTimeoutAsync(500);
            await CaptureAsync($"{name}-{label}-{scheme.ToString().ToLowerInvariant()}");
        }
    }
}

async Task CaptureAsync(string name) {
    if (args.Length != 2) return;
    Directory.CreateDirectory(args[1]);
    await browser.Page.ScreenshotAsync(new PageScreenshotOptions {
        Path = Path.Combine(args[1], name + ".png"), FullPage = true, Timeout = 20000
    });
}
