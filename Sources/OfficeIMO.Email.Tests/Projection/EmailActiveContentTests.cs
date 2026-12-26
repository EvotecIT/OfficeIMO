using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailActiveContentTests {
    [Theory]
    // Where scripts run, a noscript element ends at the first closing tag, also one inside an attribute.
    [InlineData("<p>a<noscript><b title=\"</noscript><img src=https://blocked.test/1 onerror=X()>\">x</b></noscript>", "<noscript")]
    [InlineData("<svg><a><animate attributeName=href values=javascript:X() /><text>c</text></a></svg>", "javascript:")]
    [InlineData("<svg><image><set attributeName=href to=https://blocked.test/1 /></image></svg>", "blocked.test")]
    [InlineData("<svg><style>&lt;/style&gt;&lt;img src=https://blocked.test/1&gt;</style></svg>", "<img")]
    [InlineData("<math><mtext><table><mglyph><style><img src=https://blocked.test/1></style>", "<img")]
    [InlineData("<p>a</p><!--[if IE]><img src=https://blocked.test/1><![endif]-->", "blocked.test")]
    [InlineData("<a href=https://shown.test ping=https://blocked.test/1>a</a>", "blocked.test")]
    [InlineData("<p>a</p><applet archive=https://blocked.test/1></applet>", "blocked.test")]
    [InlineData("<p>a<base href=https://blocked.test/><button formaction=https://blocked.test/1>b</button>", "blocked.test")]
    [InlineData("<frameset><frame src=https://blocked.test/1></frameset>", "<frame")]
    public void Hidden_active_content_does_not_reach_the_safe_html(string html, string unwanted) {
        string safe = Project(html);

        Assert.DoesNotContain(unwanted, safe, StringComparison.OrdinalIgnoreCase);
        // Read again, the output has to mean the same.
        if (safe.Length > 0) Assert.Equal(safe, Project(safe));

        static string Project(string html) {
            var document = new EmailDocument();
            document.Body.Html = html;
            return document.ProjectBody(new EmailBodyProjectionOptions { RemoteResourcePolicy = EmailRemoteResourcePolicy.Block }).Html;
        }
    }

    [Fact]
    public void A_stylesheet_inside_an_address_keeps_its_rules_without_remote_addresses() {
        const string Inner = "@import 'https://blocked.test/1';p{color:red;background:url(https://blocked.test/2)}";
        string outer = "@import 'data:text/css;base64," + Convert.ToBase64String(Encoding.UTF8.GetBytes(Inner)) + "';b{color:blue}";
        var document = new EmailDocument();
        document.Body.Html = "<style>@import url(\"data:text/css," + Uri.EscapeDataString(outer) + "\");</style><p>a</p>";

        string safe = document.ProjectBody().Html;
        string first = ReadImport(safe);
        string second = ReadImport(first);

        Assert.Contains("b{color:blue}", first, StringComparison.Ordinal);
        Assert.Contains("p{color:red;", second, StringComparison.Ordinal);
        Assert.DoesNotContain("blocked.test", second, StringComparison.Ordinal);

        static string ReadImport(string css) =>
            Encoding.UTF8.GetString(Convert.FromBase64String(Regex.Match(css, "data:text/css;charset=utf-8;base64,([^\"')]+)").Groups[1].Value));
    }

    [Fact]
    public void Text_for_readers_without_scripts_stays_hidden_where_the_message_hides_it() {
        var document = new EmailDocument();
        document.Body.Html = "<p>a</p><noscript>shown</noscript><noscript hidden style=\"display:none\">not shown</noscript>";

        string safe = document.ProjectBody().Html;

        Assert.Contains("<p>a</p>shown<span", safe, StringComparison.Ordinal);
        Assert.Contains("hidden", safe, StringComparison.Ordinal);
        Assert.Contains("display:none", safe.Replace(" ", string.Empty), StringComparison.Ordinal);
    }
}
