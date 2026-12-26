using System.Text.Json.Nodes;
using Newtonsoft.Json.Linq;
using Reference = Json.Path;

namespace OfficeIMO.Json.Benchmarks;

/// <summary>Queries of different kinds on the valid list. All are written so that Newtonsoft.Json reads them too.</summary>
internal static class JsonPathWorkload {
    internal const string Names = "$[*].address.city";
    internal const string Filter = "$[?(@.price < 100 && @.status == 'open')].name";
    internal const string Descendants = "$..zip";
    internal const string Slice = "$[100:900:2].tags[0]";

    /// <summary>Lists the values and their locations as each library gives them, for comparison and for reading every match.</summary>
    internal static List<string> Matches(JsonPath query, JsonData data) =>
        query.Select(data).Select(match => match.Path + " " + match.Value.GetString()).ToList();

    internal static List<string> Matches(Reference.JsonPath query, JsonNode data) =>
        query.Evaluate(data).Matches.Select(match => match.Location + " " + match.Value!.GetValue<string>()).ToList();

    /// <summary>Throws unless the three libraries select the same values in the same order.</summary>
    internal static void Validate() {
        JsonData data = JsonData.Parse(JsonWorkload.Valid);
        JsonNode node = JsonNode.Parse(JsonWorkload.Valid)!;
        JToken token = JToken.Parse(JsonWorkload.Valid);
        foreach ((string query, int count) in new[] { (Names, 1000), (Filter, 99), (Descendants, 1000), (Slice, 400) }) {
            List<string> matches = Matches(JsonPath.Parse(query), data);
            // Newtonsoft.Json has its own form of a location, so only its values can be compared.
            IEnumerable<string> values = token.SelectTokens(query).Select(value => (string)value!);
            if (matches.Count != count || !matches.SequenceEqual(Matches(Reference.JsonPath.Parse(query), node))
                || !JsonPath.Parse(query).Select(data).Select(match => match.Value.GetString()).SequenceEqual(values)) {
                throw new InvalidOperationException("The libraries do not select the same values with " + query + ".");
            }
        }
    }
}
