using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using HtmlTinkerX;
using Microsoft.Playwright;
using OfficeIMO.Email;

// Opens the safe HTML of attack samples in real browsers. See Build/Email/README.md.
string own = Path.GetFullPath(Option("--samples") ?? throw new ArgumentException("--samples is required."));
string output = Path.GetFullPath(Option("--output") ?? throw new ArgumentException("--output is required."));
string? domPurify = Option("--dompurify");
string inspectScript = File.ReadAllText(Path.Combine(Path.GetDirectoryName(own)!, "inspect.js"));
string only = Option("--only") ?? string.Empty;
HtmlBrowserEngine[] engines = (Option("--engines") ?? "Chromium").Split(',')
    .Select(name => Enum.Parse<HtmlBrowserEngine>(name, ignoreCase: true)).ToArray();
Directory.CreateDirectory(output);

const string Marker = """
    window.__ran = 0;
    for (const name of ["alert", "confirm", "prompt", "print", "open"]) window[name] = () => { window.__ran++; };
    """;

using var site = new LoopbackSite();
site.SetPage("/empty.html", "<!DOCTYPE html><meta charset=utf-8><title>Samples</title><div id=host></div>");
if (domPurify != null) site.SetPage("/samples.mjs", File.ReadAllText(domPurify), "text/javascript");

var results = new List<SampleResult>();
var versions = new SortedDictionary<string, string>(StringComparer.Ordinal);
bool failed = false;
foreach (HtmlBrowserEngine engine in engines) {
    // Playwright gives every launch a new, empty profile and removes it afterwards.
    var options = new HtmlBrowserLaunchOptions {
        Browser = engine, Headless = true, Timeout = 60000, Proxy = site.Address, InitScripts = { Marker }
    };
    if (engine == HtmlBrowserEngine.Chromium) {
        // Loopback addresses in a sample must reach the proxy too, and no name may be looked up.
        foreach (string argument in new[] { "--proxy-bypass-list=<-loopback>", "--host-resolver-rules=MAP * ~NOTFOUND , EXCLUDE 127.0.0.1" }) options.BrowserArguments.Add(argument);
    }
    await using HtmlBrowserSession session = await HtmlBrowser.OpenSessionAsync(site.Address + "/empty.html", options);
    versions[engine.ToString()] = session.Browser?.Version ?? "unknown";
    List<Sample> samples = JsonSerializer.Deserialize<List<Sample>>(File.ReadAllText(own), JsonSerializerOptions.Web)!;
    if (domPurify != null) {
        // The fixture is a script module, so the browser without network access reads it.
        string[] payloads = await session.Page.EvaluateAsync<string[]>("async () => (await import('/samples.mjs')).default.map(sample => sample.payload)");
        samples.AddRange(payloads.Select((payload, index) => new Sample("DOMPurify " + (index + 1), payload)));
    }
    samples.RemoveAll(sample => !sample.Name.Contains(only, StringComparison.OrdinalIgnoreCase));
    if (samples.Count == 0) throw new ArgumentException("No sample has a name with: " + only);
    foreach (Sample sample in samples) {
        string safe = Clean(sample.Html);
        // A message left with nothing says so instead, which is not a change of its content.
        string again = safe.Length == 0 ? safe : Clean(safe);
        var result = new SampleResult(engine.ToString(), sample.Name, sample.Html, safe) {
            // The control shows that this sample does something in this browser when nothing cleans it.
            Control = await OpenAsync(session, sample.Html, insert: false),
            Document = await OpenAsync(session, safe, insert: false),
            Inserted = await OpenAsync(session, safe, insert: true),
            Page = await OpenAsync(session, Export(sample.Html), insert: false, isPage: true),
            SecondPass = again == safe ? null : again
        };
        results.Add(result);
        foreach ((string way, Observation seen) in new[] { ("document", result.Document), ("inserted", result.Inserted), ("page", result.Page) }) {
            if (seen.IsClean) continue;
            failed = true;
            Console.WriteLine($"FAILED {engine} {sample.Name} ({way}): {seen}");
        }
        if (result.SecondPass != null) {
            failed = true;
            Console.WriteLine($"FAILED {engine} {sample.Name}: a second cleaning changes the result");
        }
    }
    int count = results.Count(result => result.Engine == engine.ToString());
    int scripts = results.Count(result => result.Engine == engine.ToString() && result.Control.ScriptsRun > 0);
    int requests = results.Count(result => result.Engine == engine.ToString() && result.Control.Requests.Length > 0);
    Console.WriteLine($"{engine} {versions[engine.ToString()]}: {count} samples; uncleaned, {scripts} run a script and {requests} send a request.");
    // Without this the checks above could pass because nothing was observed at all.
    if (only.Length == 0 && (scripts == 0 || requests == 0)) throw new InvalidOperationException("The uncleaned samples did nothing, so this run proves nothing.");
}

File.WriteAllText(Path.Combine(output, "safe-html-browser.json"), JsonSerializer.Serialize(new {
    browsers = versions,
    ownSamplesSha256 = Hash(own),
    domPurifySamplesSha256 = domPurify == null ? null : Hash(domPurify),
    results
}, new JsonSerializerOptions { WriteIndented = true }));
return failed ? 1 : 0;

string? Option(string name) {
    int index = Array.IndexOf(args, name);
    return index < 0 ? null : args[index + 1];
}

static string Hash(string path) => Convert.ToHexStringLower(SHA256.HashData(File.ReadAllBytes(path)));

static EmailDocument CreateMessage(string html) {
    EmailDocument document = EmailDocument.Create();
    document.Subject = "Sample";
    document.Body.Html = html;
    return document;
}

static string Clean(string html) => CreateMessage(html).ProjectBody().Html;

static string Export(string html) => CreateMessage(html).ToHtml();

async Task<Observation> OpenAsync(HtmlBrowserSession session, string html, bool insert, bool isPage = false) {
    // An uncleaned sample can leave its page in any state, so each one gets its own.
    IPage page = await session.Context.NewPageAsync();
    try {
        site.TakeRefused();
        string content = isPage ? html : "<!DOCTYPE html><html><head><meta charset=utf-8><title>Sample</title></head><body>" + html + "</body></html>";
        site.SetPage("/sample.html", content);
        try {
            await page.GotoAsync(site.Address + (insert ? "/empty.html" : "/sample.html"), new() { Timeout = 10000 });
            if (insert) {
                // Reading the content back and inserting it again is what an editor or a reply does.
                await page.EvaluateAsync("html => { const host = document.getElementById('host'); host.innerHTML = html; host.innerHTML = host.innerHTML; }", html);
            }
        } catch (Exception exception) when (exception is PlaywrightException or TimeoutException) {
            // Only samples that act on their page stop it from loading; what they did is read below.
        }
        await page.WaitForTimeoutAsync(60);
        int ran = 0;
        string[] active = [];
        try {
            ran = await page.EvaluateAsync<int>("() => window.__ran || 0");
            active = await page.EvaluateAsync<string[]>(inspectScript);
        } catch (Exception exception) when (exception is PlaywrightException or TimeoutException) {
            active = ["the page could not be inspected: " + exception.Message.Split('\n')[0]];
        }
        return new Observation(ran, active.Distinct().ToArray(), site.TakeRefused().Distinct().ToArray());
    } finally {
        await page.CloseAsync();
    }
}

internal sealed record Sample(string Name, string Html);

internal sealed record Observation(int ScriptsRun, string[] ActiveContent, string[] Requests) {
    internal bool IsClean => ScriptsRun == 0 && ActiveContent.Length == 0 && Requests.Length == 0;
    public override string ToString() => new StringBuilder().Append(ScriptsRun).Append(" scripts; ")
        .AppendJoin(", ", ActiveContent.Concat(Requests)).ToString();
}

internal sealed record SampleResult(string Engine, string Name, string Html, string Safe) {
    public required Observation Control { get; init; }
    public required Observation Document { get; init; }
    public required Observation Inserted { get; init; }
    public required Observation Page { get; init; }
    public string? SecondPass { get; init; }
}
