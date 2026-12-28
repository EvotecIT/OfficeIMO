using System.Text;
using System.Text.Json;
using System.Globalization;
using HtmlTinkerX;
using Microsoft.Playwright;
using OfficeIMO.Excel;

internal static class ExampleVerifier {
    internal static async Task RunAsync(HtmlBrowserSession session, string example, string evidence, bool screenshots, bool translatedLabels = false) {
        IPage page = session.Page;
        var external = new List<string>();
        var errors = new List<string>();
        var consoleErrors = new List<string>();
        EventHandler<string> pageError = (_, message) => errors.Add(message);
        EventHandler<IConsoleMessage> consoleError = (_, message) => { if (message.Type == "error") consoleErrors.Add(message.Text); };
        page.PageError += pageError; page.Console += consoleError;
        var headers = translatedLabels ? new Dictionary<string, string> { ["name"] = "Nazwa", ["site"] = "Lokalizacja", ["latency"] = "Opóźnienie (ms)" }
            : new Dictionary<string, string> { ["name"] = "Name", ["site"] = "Site", ["latency"] = "Latency (ms)" };
        Func<IRoute, Task> blockExternal = async route => {
            if (route.Request.Url.StartsWith("http", StringComparison.OrdinalIgnoreCase)) {
                external.Add(route.Request.Url);
                await route.AbortAsync();
            } else await route.ContinueAsync();
        };
        await session.Context.RouteAsync("**/*", blockExternal);
        try {
        foreach (string entry in new[] { "current-view.html", "current-view-bundle.html" }) {
            await page.SetViewportSizeAsync(1280, 800);
            await page.GotoAsync(new Uri(Path.Combine(example, entry)).AbsoluteUri, new() { WaitUntil = WaitUntilState.Load });
            await page.WaitForFunctionAsync("typeof OfficeIMO !== 'undefined' && document.querySelector('table').tBodies[0].rows.length === 3");
            if (translatedLabels) await page.EvaluateAsync("labels => { for (const cell of document.querySelector('table').tHead.rows[0].cells) { const field = cell.dataset.field; if (!Object.hasOwn(labels, field)) throw Error('Example field identity is missing.'); cell.textContent = labels[field]; } }", headers);
            await page.Locator("#filter").FillAsync("Warsaw");
            await page.Locator("#sort").ClickAsync();
            await page.Locator("#move-site").ClickAsync();
            string baseName = Path.GetFileNameWithoutExtension(entry);
            var download = await page.RunAndWaitForDownloadAsync(() => page.Locator("#export-xlsx").ClickAsync());
            string xlsx = Path.Combine(evidence, baseName + ".xlsx");
            await download.SaveAsAsync(xlsx);
            WorkbookVerifier.Verify(xlsx);
            using (var reader = ExcelDocument.OpenReader(xlsx, new ExcelReaderOptions { HasHeaderRow = false })) {
                WorkbookVerifier.Require(reader.Read() && reader.GetString(0) == headers["site"] && reader.GetString(1) == headers["name"] && reader.GetString(2) == headers["latency"], "Example column order/translated headings differ.");
                WorkbookVerifier.Require(reader.Read() && reader.GetString(0) == "Warsaw" && reader.GetString(1) == "DC03" && Convert.ToDouble(reader.GetValue(2)) == 21, "Example sort/filter differs.");
                WorkbookVerifier.Require(reader.Read() && reader.GetString(1) == "DC01" && !reader.Read(), "Example exported extra rows.");
            }
            VerifyLatencyStyle(xlsx);
            if (screenshots) await page.ScreenshotAsync(new() { Path = Path.Combine(evidence, baseName + "-wide.png"), FullPage = true });
            await page.Locator("#hide-site").ClickAsync();
            download = await page.RunAndWaitForDownloadAsync(() => page.Locator("#export-csv").ClickAsync());
            string csv = Path.Combine(evidence, baseName + ".csv");
            await download.SaveAsAsync(csv);
            byte[] expected = Csv(headers["name"] + "," + headers["latency"] + "\r\nDC03,21\r\nDC01,12.5\r\n");
            WorkbookVerifier.Require(File.ReadAllBytes(csv).SequenceEqual(expected), "Example visibility/CSV projection differs.");
            await page.SetViewportSizeAsync(390, 740);
            WorkbookVerifier.Require(await page.EvaluateAsync<bool>("document.documentElement.scrollWidth <= innerWidth"), "Compact example scrolls horizontally.");
            if (screenshots) await page.ScreenshotAsync(new() { Path = Path.Combine(evidence, baseName + "-compact.png"), FullPage = true });
            await page.Locator("#filter").FillAsync("no matching controller");
            download = await page.RunAndWaitForDownloadAsync(() => page.Locator("#export-xlsx").ClickAsync());
            xlsx = Path.Combine(evidence, baseName + "-empty.xlsx");
            await download.SaveAsAsync(xlsx);
            WorkbookVerifier.Verify(xlsx);
            using (var reader = ExcelDocument.OpenReader(xlsx, new ExcelReaderOptions { HasHeaderRow = false })) {
                WorkbookVerifier.Require(reader.Read() && reader.GetString(0) == headers["name"] && reader.GetString(1) == headers["latency"] && !reader.Read(), "Empty example must retain only the current visible headings.");
            }
            download = await page.RunAndWaitForDownloadAsync(() => page.Locator("#export-csv").ClickAsync());
            csv = Path.Combine(evidence, baseName + "-empty.csv"); await download.SaveAsAsync(csv);
            WorkbookVerifier.Require(File.ReadAllBytes(csv).SequenceEqual(Csv(headers["name"] + "," + headers["latency"] + "\r\n")), "Empty CSV must retain only the current visible headings.");
        }
        WorkbookVerifier.Require(external.Count == 0, "Offline example attempted external requests.");
        WorkbookVerifier.Require(errors.Count == 0 && consoleErrors.Count == 0, "Offline example runtime/console errors: " + string.Join("; ", errors.Concat(consoleErrors)));
        File.WriteAllText(Path.Combine(evidence, "example-report.json"), JsonSerializer.Serialize(new {
            passed = true, protocol = "file:", labels = translatedLabels ? "explicit Polish test labels selected by stable field" : "default English labels",
            headers, externalRequests = external.Count, errors, consoleErrors, scenarios = new[] { "filter Warsaw", "reverse name", "move Site", "hide Site", "typed and styled latency", "empty visible headings only" },
            captures = new[] { "1280x800 after XLSX", "390x740 after Site hidden" }
        }, new JsonSerializerOptions { WriteIndented = true }));
        Console.WriteLine("Passed inline and bundled file:// example exports with " + (translatedLabels ? "translated" : "default") + " headings.");
        } finally {
            page.PageError -= pageError; page.Console -= consoleError;
            await session.Context.UnrouteAsync("**/*", blockExternal);
        }
    }

    private static byte[] Csv(string text) => new UTF8Encoding(true).GetPreamble().Concat(Encoding.UTF8.GetBytes(text)).ToArray();

    private static void VerifyLatencyStyle(string path) {
        using var package = new WorkbookMarkup(path);
        var s = WorkbookMarkup.Sheet;
        var cells = WorkbookMarkup.Read(package.Worksheet(package.Sheets.Single())).Descendants(s + "c");
        var high = cells.Single(cell => (string?)cell.Attribute("r") == "C2");
        var ordinary = cells.Single(cell => (string?)cell.Attribute("r") == "C3");
        WorkbookVerifier.Require((string?)high.Attribute("t") is null or "n" &&
            double.TryParse(high.Element(s + "v")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double highValue) && highValue == 21 &&
            (string?)ordinary.Attribute("t") is null or "n" &&
            double.TryParse(ordinary.Element(s + "v")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double ordinaryValue) && ordinaryValue == 12.5, "Renamed latency must stay numeric.");
        var styles = package.Styles;
        var format = styles.Element(s + "cellXfs")!.Elements(s + "xf").ElementAt((int)high.Attribute("s")!);
        var fill = styles.Element(s + "fills")!.Elements(s + "fill").ElementAt((int)format.Attribute("fillId")!);
        var font = styles.Element(s + "fonts")!.Elements(s + "font").ElementAt((int)format.Attribute("fontId")!);
        WorkbookVerifier.Require((string?)fill.Descendants(s + "fgColor").Single().Attribute("rgb") == "FFFCE4D6" &&
            (string?)font.Element(s + "color")?.Attribute("rgb") == "FF9C0006" &&
            font.Element(s + "b") is { } bold && (string?)bold.Attribute("val") is null or "1" or "true",
            "Renamed latency lost its high-value highlight.");
        WorkbookVerifier.Require(styles.Element(s + "numFmts")!.Elements(s + "numFmt").Any(number =>
            (uint?)number.Attribute("numFmtId") == (uint)format.Attribute("numFmtId")! && (string?)number.Attribute("formatCode") == "0.00"),
            "Renamed latency lost its numeric format.");
    }
}
