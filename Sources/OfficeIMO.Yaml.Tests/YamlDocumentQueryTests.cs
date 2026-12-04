using Xunit;

namespace OfficeIMO.Yaml.Tests;

public class YamlDocumentQueryTests {
    private const string Services = """
        defaults: &defaults
          port: 80
          enabled: true
        services:
          - name: web
            image: nginx:1.27
            <<: *defaults
            port: 8080
          - name: api
            image: api:2
            port: "8080"
            enabled: false
          - name: worker
            image: worker:1
            labels:
              "app.kubernetes.io/name": worker
        """;

    [Theory]
    [InlineData("services[*].name", "web,api,worker")]
    [InlineData("services.*.name", "web,api,worker")]
    [InlineData("$..image", "nginx:1.27,api:2,worker:1")]
    [InlineData("services[-1].name", "worker")]
    [InlineData("services[?(@.name == 'api')].image", "api:2")]
    [InlineData("services[?@.port == 8080].name", "web")]
    [InlineData("services[?(@.port == '8080')].name", "api")]
    [InlineData("services[?(@.port >= 100)].name", "web")]
    [InlineData("services[?(@.enabled == true)].name", "web")]
    [InlineData("services[?(!@.enabled)].name", "worker")]
    [InlineData("services[?(@.labels && @.name != 'web')].name", "worker")]
    [InlineData("services[?(@.name == 'web' || @.port == '8080')].name", "web,api")]
    [InlineData("services[?(@.labels[\"app.kubernetes.io/name\"] == 'worker')].image", "worker:1")]
    [InlineData("services[?(@.missing == null)].name", "")]
    [InlineData("services[?(@.name < 'b')].name", "api")]
    public void QueriesSelectNodesInDocumentOrder(string query, string expected) {
        IReadOnlyList<YamlQueryMatch> matches = YamlDocument.Parse(Services).Query(query);
        Assert.Equal(expected, string.Join(",", matches.Select(m => m.Node.AsString())));
    }

    [Fact]
    public void PathsAddressEachMatchAndNodesKeepTheirPositions() {
        YamlDocument document = YamlDocument.Parse(Services);

        IReadOnlyList<YamlQueryMatch> matches = document.Query("$..name");

        Assert.Equal(new[] { "services[0].name", "services[1].name", "services[2].name" }, matches.Select(m => m.Path));
        Assert.All(matches, m => Assert.Same(m.Node, document.Select(m.Path)));
        Assert.Equal(new[] { 5, 9, 13 }, matches.Select(m => m.Node.Start.Line));
        Assert.Equal("services[2].labels[\"app.kubernetes.io/name\"]", document.Query("..labels.*").Single().Path);
        Assert.Equal("$", document.Query("$").Single().Path);
    }

    [Fact]
    public void WildcardsSeeMergedKeysAndRecursiveDescentWalksTheNodesAsWritten() {
        YamlDocument document = YamlDocument.Parse(Services);

        // Own keys first, then merged keys the mapping does not override; the << key itself is not a value.
        Assert.Equal(new[] { "nginx:1.27", "8080", "web", "true" }.OrderBy(v => v),
            document.Query("services[0].*").Select(m => m.Node.AsString()).OrderBy(v => v));
        Assert.Equal("services[0].enabled", document.Query("services[?(@.enabled == true)].enabled").Single().Path);
        // The aliased defaults are visited once, where they are written.
        Assert.Equal(new[] { "defaults.port", "services[0].port", "services[1].port" }, document.Query("..port").Select(m => m.Path));
    }

    [Fact]
    public void EverySelectPathIsAQueryForTheSameNode() {
        YamlDocument document = YamlDocument.Parse(Services);
        foreach (string path in new[] { "services[0].image", "$.services[2].labels[\"app.kubernetes.io/name\"]", ".defaults.port", "services[0].enabled" }) {
            Assert.Same(document.Select(path), document.Query(path).Single().Node);
        }
        Assert.Empty(document.Query("services[7].name"));
        Assert.Empty(document.Query("defaults.port.deeper"));
    }

    [Fact]
    public void StreamQueriesPickDocumentsByIndexWildcardOrFilter() {
        YamlDocument document = YamlDocument.Parse("""
            kind: Deployment
            metadata: {name: web}
            ---
            kind: Service
            metadata: {name: web-svc}
            ---
            kind: Service
            metadata: {name: api-svc}
            """);

        IReadOnlyList<YamlQueryMatch> services = document.Query("$[?(@.kind == 'Service')].metadata.name");

        Assert.Equal(new[] { "$[1].metadata.name", "$[2].metadata.name" }, services.Select(m => m.Path));
        Assert.All(services, m => Assert.Same(m.Node, document.Select(m.Path)));
        Assert.Equal(new[] { "web", "web-svc", "api-svc" }, document.Query("$[*].metadata.name").Select(m => m.Node.AsString()));
        Assert.Equal("api-svc", document.Query("$[-1].metadata.name").Single().Node.AsString());
        Assert.Equal("Deployment", document.Query("kind").Single().Node.AsString());
    }

    [Fact]
    public void RootedQueriesDistinguishDocumentSelectorsFromKeysOnTheFirstDocument() {
        using YamlDocument document = YamlDocument.Parse("'dotted.key': first\n---\nother: second\n");

        YamlQueryMatch named = Assert.Single(document.Query("$[\"dotted.key\"]"));
        YamlQueryMatch wildcard = Assert.Single(document.Query("$.*"));
        Assert.Equal("first", named.Node.AsString());
        Assert.Same(document.Select("$[\"dotted.key\"]"), named.Node);
        Assert.Same(named.Node, wildcard.Node);
        Assert.Same(wildcard.Node, document.Select(wildcard.Path));
    }

    [Theory]
    [InlineData(YamlDuplicateKeyPolicy.FirstWins, "first", "middle")]
    [InlineData(YamlDuplicateKeyPolicy.LastWins, "middle", "last")]
    public void WildcardsAndRecursiveDescentReturnAddressableDuplicateKeyWinners(
        YamlDuplicateKeyPolicy policy, string first, string second) {
        using YamlDocument document = YamlDocument.Parse("a: {leaf: first}\nb: {leaf: middle}\na: {leaf: last}\n",
            new YamlLoadOptions { DuplicateKeys = policy });

        foreach (string query in new[] { "*.leaf", "..leaf" }) {
            IReadOnlyList<YamlQueryMatch> matches = document.Query(query);
            Assert.Equal(new[] { first, second }, matches.Select(match => match.Node.AsString()));
            Assert.All(matches, match => Assert.Same(match.Node, document.Select(match.Path)));
        }
    }

    [Fact]
    public void WildcardResultPathsRoundTripLiteralAsterisksAndShadowedCollectionKeys() {
        using YamlDocument document = YamlDocument.Parse("""
            '*': literal
            '[a, b]': scalar
            [a, b]: shadowed
            [c, d]: collection
            """);

        IReadOnlyList<YamlQueryMatch> matches = document.Query("*");
        Assert.Equal(new[] { "literal", "scalar", "collection" }, matches.Select(match => match.Node.AsString()));
        Assert.All(matches, match => {
            Assert.Same(match.Node, document.Select(match.Path));
            Assert.Same(match.Node, Assert.Single(document.Query(match.Path)).Node);
        });
    }

    [Fact]
    public void JsonDocumentsAnswerTheSameQueries() {
        YamlDocument document = YamlDocument.Parse("""
            {
              "services": [
                {"name": "web", "port": 8080},
                {"name": "api", "port": "8080"}
              ]
            }
            """);

        YamlQueryMatch match = document.Query("services[?(@.port == 8080)].name").Single();

        Assert.Equal("web", match.Node.AsString());
        Assert.Equal("services[0].name", match.Path);
        Assert.Equal(3, match.Node.Start.Line);
    }

    [Fact]
    public void NodeQueriesAreRelativeToTheNode() {
        YamlNode services = YamlDocument.Parse(Services).Select("services")!;

        YamlQueryMatch match = services.Query("[?(@.name == 'worker')].image").Single();

        Assert.Equal("[2].image", match.Path);
        Assert.Same(match.Node, services.Select(match.Path));
    }

    [Fact]
    public void NumericFiltersKeepYamlIntegersOutsideInt64Exact() {
        using YamlDocument document = YamlDocument.Parse("""
            ids: [10000000000000000000000000000000000000, 10000000000000000000000000000000000001, "10000000000000000000000000000000000001"]
            """);

        Assert.Equal("ids[1]", Assert.Single(document.Query("ids[?(@ == 10000000000000000000000000000000000001)]")).Path);
        Assert.Equal("ids[0]", Assert.Single(document.Query("ids[?(@ < 10000000000000000000000000000000000001)]")).Path);
    }

    [Fact]
    public void NumericFiltersKeepYamlFractionsAndFiniteExponentsExact() {
        using YamlDocument document = YamlDocument.Parse("""
            values: [0.123456789012345678901, 0.123456789012345678902, "0.123456789012345678902", 1.0e+500, .inf]
            """);

        Assert.Equal("values[1]", Assert.Single(document.Query("values[?(@ == 0.123456789012345678902)]")).Path);
        Assert.Equal("values[0]", Assert.Single(document.Query("values[?(@ < 0.123456789012345678902)]")).Path);
        Assert.Equal("values[3]", Assert.Single(document.Query("values[?(@ == 1e500)]")).Path);
        Assert.Equal("values[4]", Assert.Single(document.Query("values[?(@ > 1e500)]")).Path);
    }

    [Theory]
    [InlineData(YamlSchema.Core, "0x8000000000000000", "0x8000000000000001")]
    [InlineData(YamlSchema.Core, "0o1000000000000000000000", "0o1000000000000000000001")]
    [InlineData(YamlSchema.Yaml11, "01000000000000000000000", "01000000000000000000001")]
    [InlineData(YamlSchema.Yaml11, "153722867280912930:8", "153722867280912930:9")]
    public void NumericFiltersRespectYamlIntegerBases(YamlSchema schema, string lower, string higher) {
        using YamlDocument document = YamlDocument.Parse($"ids: [{lower}, {higher}]", new YamlLoadOptions { Schema = schema });

        Assert.Equal("ids[1]", Assert.Single(document.Query("ids[?(@ == 9223372036854775809)]")).Path);
        Assert.Equal("ids[0]", Assert.Single(document.Query("ids[?(@ < 9223372036854775809)]")).Path);
    }

    [Theory]
    [InlineData("services[")]
    [InlineData("services..")]
    [InlineData("services[?(@.name == )]")]
    [InlineData("services[?(@.name == 'web']")]
    [InlineData("services[?('web')]")]
    [InlineData("services[?($.name == 'web')]")]
    [InlineData("services['open]")]
    public void MalformedQueriesThrowWhateverTheData(string query) {
        Assert.Throws<ArgumentException>(() => YamlDocument.Parse(Services).Query(query));
        Assert.Throws<ArgumentException>(() => YamlDocument.Parse("{}").Query(query));
    }
}
