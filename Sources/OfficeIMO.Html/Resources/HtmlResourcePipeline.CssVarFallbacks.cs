using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

public static partial class HtmlResourcePipeline {
    private static readonly ConditionalWeakTable<string, Dictionary<int, CssFunctionArguments>> FunctionArguments = new();

    /// <summary>
    /// The fallbacks of the var() functions in one style text or value. Found once, so that an image does not search
    /// every var() around it, and every bracket inside those, again.
    /// </summary>
    private sealed class CssVarFallbacks {
        // In source order and never overlapping: a fallback inside another one never decides.
        private readonly List<CssVarFallback> _outermost = new();

        internal CssVarFallbacks(string css, IEnumerable<Match> vars, int end, Func<Match, bool> isCandidate) {
            Dictionary<int, CssFunctionArguments> functions = FunctionArguments.GetValue(css, ReadFunctionArguments);
            var fallbacks = new List<CssVarFallback>();
            foreach (Match match in vars) {
                int open = css.IndexOf('(', match.Index);
                if (open >= 0
                    && functions.TryGetValue(open, out CssFunctionArguments arguments)
                    && arguments.FirstComma >= 0
                    && arguments.Close <= end
                    && IsCssFunctionNameAt(css, match.Index, "var")
                    && !IsInsideCssString(css, match.Index)
                    && isCandidate(match)) {
                    fallbacks.Add(new CssVarFallback(match, arguments.FirstComma, arguments.Close));
                }
            }

            fallbacks.Sort((left, right) => left.Comma.CompareTo(right.Comma));
            foreach (CssVarFallback fallback in fallbacks) {
                if (_outermost.Count == 0 || fallback.Comma > _outermost[_outermost.Count - 1].Close) _outermost.Add(fallback);
            }
        }

        /// <summary>Returns the outermost fallback that contains <paramref name="index"/>.</summary>
        internal CssVarFallback? FindAround(int index) {
            int low = 0, high = _outermost.Count;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (_outermost[middle].Comma < index) low = middle + 1;
                else high = middle;
            }
            return low > 0 && index < _outermost[low - 1].Close ? _outermost[low - 1] : null;
        }
    }

    private sealed class CssVarFallback {
        internal CssVarFallback(Match variable, int comma, int close) {
            Variable = variable;
            Comma = comma;
            Close = close;
        }

        internal Match Variable { get; }
        internal int Comma { get; }
        internal int Close { get; }
        internal string Name => DecodeCssEscapes(Variable.Groups["name"].Value);

        /// <summary>Whether the variable has a value, once an image in this fallback asked for it.</summary>
        internal bool? IsResolved { get; set; }
    }

    private readonly struct CssFunctionArguments {
        internal CssFunctionArguments(int firstComma, int close) {
            FirstComma = firstComma;
            Close = close;
        }

        internal int FirstComma { get; }
        internal int Close { get; }
    }

    /// <summary>Returns the closing bracket and the first comma of every closed bracket, by its opening position.</summary>
    private static Dictionary<int, CssFunctionArguments> ReadFunctionArguments(string css) {
        var functions = new Dictionary<int, CssFunctionArguments>();
        var open = new Stack<int>();
        var commas = new Stack<int>();
        char quote = '\0';
        for (int index = 0; index < css.Length; index++) {
            char current = css[index];
            if (current == ',') {
                if (quote == '\0' && commas.Count > 0 && commas.Peek() < 0) {
                    commas.Pop();
                    commas.Push(index);
                }
                index = HtmlInlinePayload.SkipFrom(css, index);
                continue;
            }
            if (quote != '\0') {
                if (current == quote && !IsEscaped(css, index)) quote = '\0';
                continue;
            }
            if (current is '\'' or '"') {
                quote = current;
            } else if (current == '(') {
                open.Push(index);
                commas.Push(-1);
            } else if (current == ')' && open.Count > 0) {
                functions.Add(open.Pop(), new CssFunctionArguments(commas.Pop(), index));
            }
        }
        return functions;
    }
}
