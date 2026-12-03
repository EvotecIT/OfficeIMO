using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using OfficeIMO.Workflows;

namespace OfficeIMO.TestAssets;

internal sealed class WebArticleEpubFixture : HttpMessageHandler {
    internal const string Origin = "https://articles.example";
    internal const string News = """
        <!doctype html>
        <html lang="en-GB" dir="ltr"><head><title>Gazette front matter</title>
        <meta property="og:title" content="Harbour restoration">
        <meta property="og:site_name" content="Harbour Gazette">
        <meta property="article:published_time" content="2026-03-08">
        <link rel="canonical" href="/news/harbour?campaign=morning"></head>
        <body><header>Gazette masthead</header><nav><a href="/weather">Weather navigation</a></nav>
        <main><article><h1>Restoring the old harbour</h1><p class="byline">Ada Rivera</p>
        <p>Engineers restored the old harbour wall with stone from the original quarry.</p>
        <p><a href="#old-revision">See the repair note</a>.</p>
        <h2><a id="revision" name="old-revision">Work on the eastern pier</a></h2>
        <p>The crew reassembled the pier from surviving stones.</p>
        <ol start="5" reversed><li>Number the stones.</li><li value="-2">Mark replacement stones.</li></ol>
        <fieldset disabled><ul><li><input type="checkbox" checked aria-label="Numbered the stones."></li>
        <li><input type="checkbox">Logged the replacement stones.</li></ul></fieldset>
        <table><tbody><tr><th id="pier" scope="rowgroup" rowspan=" 0">Eastern pier</th>
        <td headers="pier">Numbered</td></tr>
        <tr><td headers="pier">Marked</td></tr></tbody></table>
        <p><a href="mailto:harbour@example.org">Email the harbour office</a>
        or <a href="tel:+12025550144">call the harbour office</a>.</p>
        <section id="comments"><p>The comments thread includes a misleading claim about the harbour.</p></section>
        </article><aside><p>Sidebar: register for the weekly tide report.</p></aside></main>
        </body></html>
        """;

    internal const string Blog = """
        <!doctype html><html><head><title>Orchard diary</title></head>
        <body><div class="post"><h1>Pruning the <em>orchard</em></h1>
        <blog-prose><p>We planted the old orchard anew after the winter storms.</p></blog-prose>
        <figure><img loading="lazy" width="1" height="1" src="/placeholder.png" data-src="images/tree.png" alt="Young apple tree">
        <figcaption>One tree from the spring planting.</figcaption></figure>
        <p><a href="#tree-photo">See the orchard photo</a>.</p>
        <picture><source srcset="images/unavailable.webp"><img id="tree-photo" src="images/tree.png" alt="Apple tree fallback"></picture>
        <p><img src="/tagged.png" width="1" height="1" alt=""></p>
        <p><img src="/analytics/tracking-pixel.gif" alt=""></p>
        <p><img src="/spacer.png?token=private" alt=""></p>
        <p><img src="/unavailable.png" alt="The east orchard in its first spring"></p>
        <p><img src="/over-budget.png" alt=""></p>
        <p><img src="/blocked.png" alt=""></p></div></body></html>
        """;

    internal const string Schema = """
        <!doctype html><html><head>
        <script type="application/ld+json">
        {"@context":"https://schema.org","@graph":[{"@type":"WebSite","name":"Unrelated"},
        {"@type":["Article","TechArticle"],"headline":"Cartes côtières","inLanguage":"fr-CA",
         "author":[{"@type":"Person","name":"Camille Roy"},{"name":"Léa Martin"}],
         "publisher":{"name":"Revue maritime"},"datePublished":"2026-06-05T13:00:00Z",
         "mainEntityOfPage":{"@id":"https://articles.example/maps/reference"}}]}
        </script></head><body><main>
        <h1>Le relevé du littoral</h1><p>Les cartes du littoral ont été mises à jour au début du printemps.</p>
        </main></body></html>
        """;

    internal const string Scripted = """
        <!doctype html><html><head><script src="/inject.js"></script><title>Archives index</title></head>
        <body><article xml:lang="en-NZ"><header><h1 itemprop="headline">Station log</h1>
        <span itemprop="author">Mina Gray</span><time itemprop="datePublished" datetime="2026-09-10">10 September</time>
        <span itemprop="publisher">Station Notes</span></header>
        <div itemprop="articleBody"><p>The station logged the first spring rainfall.</p>
        <script>document.querySelector("article").append("Injected weather reading");</script>
        <p onclick="fetch('/beacon')">The paper log also records wind direction and temperature measured at sunrise.</p>
        <p><a href="#revision">Read the update</a>.</p>
        <p id="revision">The observer checked the rain gauge after walking across the upper paddock.</p>
        </div></article></body></html>
        """;

    internal static readonly byte[] Tree = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAIAAAAmkwkpAAAAEElEQVR4nGP4r+AARwzEcQBGohXx+N7c6gAAAABJRU5ErkJggg==");
    private static readonly byte[] Spacer = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4r+AAAAOBAWB6L3EQAAAAAElFTkSuQmCC");

    internal List<string> Requests { get; } = new List<string>();

    internal static WebArticleSource[] Sources() => new[] {
        new WebArticleSource(new Uri(Origin + "/news/harbour")),
        new WebArticleSource(new Uri(Origin + "/blog")),
        new WebArticleSource(new Uri(Origin + "/maps"), Schema),
        new WebArticleSource(new Uri(Origin + "/station"), Scripted)
    };

    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Uri uri = request.RequestUri!;
        if (uri.Host != "articles.example") throw new InvalidOperationException("The capture reached an unexpected host.");
        Requests.Add(uri.AbsolutePath);
        HttpResponseMessage response = uri.AbsolutePath switch {
            "/news/harbour" => Html(News),
            "/blog" => Redirect("/journal/entry"),
            "/journal/entry" => Html(Blog),
            "/journal/images/tree.png" => Image(Tree),
            "/spacer.png" => Image(Spacer),
            "/over-budget.png" or "/large" => Image(new byte[4096]),
            "/unavailable.png" or "/journal/images/unavailable.webp" => new HttpResponseMessage(HttpStatusCode.NotFound),
            "/blocked.png" => Redirect("https://127.0.0.1/image.png"),
            _ => throw new InvalidOperationException("The capture requested an unexpected resource: " + uri.AbsolutePath)
        };
        response.RequestMessage = request;
        return Task.FromResult(response);
    }

    private static HttpResponseMessage Html(string html) => new HttpResponseMessage(HttpStatusCode.OK) {
        Content = new StringContent(html, Encoding.UTF8, "text/html")
    };

    private static HttpResponseMessage Image(byte[] bytes) {
        var content = new ByteArrayContent(bytes);
        content.Headers.ContentType = new MediaTypeHeaderValue("image/png");
        return new HttpResponseMessage(HttpStatusCode.OK) { Content = content };
    }

    private static HttpResponseMessage Redirect(string target) {
        var response = new HttpResponseMessage(HttpStatusCode.Redirect);
        response.Headers.Location = new Uri(target, UriKind.RelativeOrAbsolute);
        return response;
    }
}
