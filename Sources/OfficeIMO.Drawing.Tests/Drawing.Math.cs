using OfficeIMO.Drawing;
using OfficeIMO.Word;
using System.Globalization;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public class DrawingMathTests {
    [Fact]
    public void MathFactoryBuildsReusableStructuredExpression() {
        OfficeMathExpression expression = OfficeMath.Row(
            OfficeMath.Fraction(
                OfficeMath.Row(OfficeMath.Superscript(OfficeMath.Identifier("x"), OfficeMath.Number("2")), OfficeMath.Operator("+"), OfficeMath.Number("1")),
                OfficeMath.Identifier("y")),
            OfficeMath.Operator("="),
            OfficeMath.Radical(OfficeMath.Identifier("z")));

        Assert.Equal(OfficeMathKind.Row, expression.Kind);
        Assert.Contains("(x^(2)+1)/(y)", expression.ToPlainText());
        Assert.Contains("sqrt(z)", expression.ToPlainText());
    }

    [Fact]
    public void MathMlRoundTripsCoreStructures() {
        OfficeMathExpression source = OfficeMath.Matrix(2, 2,
            OfficeMath.Identifier("a"), OfficeMath.Identifier("b"),
            OfficeMath.Identifier("c"), OfficeMath.Fraction(OfficeMath.Number("1"), OfficeMath.Number("2")));

        string mathMl = OfficeMathMarkup.ToMathMl(source, display: true);
        OfficeMathExpression parsed = OfficeMathMarkup.FromMathMl(mathMl);

        Assert.Contains("<math", mathMl);
        Assert.Contains("display=\"block\"", mathMl);
        Assert.Contains("<mfrac>", mathMl);
        Assert.Equal("[a, b; c, (1)/(2)]", parsed.ToPlainText());
    }

    [Fact]
    public void MathMlSerializerOutputRoundTripsFunctionsAndNaryOperators() {
        OfficeMathExpression[] expressions = {
            OfficeMath.Function("sin", OfficeMath.Superscript(OfficeMath.Identifier("x"), OfficeMath.Number("2"))),
            OfficeMath.Nary("∑", OfficeMath.Identifier("x"),
                OfficeMath.Row(OfficeMath.Identifier("i"), OfficeMath.Operator("="), OfficeMath.Number("0")),
                OfficeMath.Identifier("n")),
            OfficeMath.Nary("∫", OfficeMath.Identifier("f"))
        };

        Assert.All(expressions, expression =>
            Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression))));
    }

    [Fact]
    public void MathMlSerializerOutputPreservesUnderbars() {
        OfficeMathExpression expression = OfficeMath.Underbar(OfficeMath.Identifier("x"));

        Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression)));
    }

    [Fact]
    public void MathMlMultiScriptsWithoutPrescriptsImportAsRightSideScripts() {
        const string mathMl = "<math xmlns=\"http://www.w3.org/1998/Math/MathML\">" +
            "<mmultiscripts><mi>x</mi><mi>i</mi><mi>j</mi></mmultiscripts></math>";

        OfficeMathExpression expression = OfficeMathMarkup.FromMathMl(mathMl);

        Assert.Equal(OfficeMathKind.SubSuperscript, expression.Kind);
        Assert.Equal("x", expression.Children[0].Text);
        Assert.Equal("i", expression.Children[1].Text);
        Assert.Equal("j", expression.Children[2].Text);
    }

    [Theory]
    [InlineData("<none/><mn>2</mn>", OfficeMathKind.Superscript, "x^(2)")]
    [InlineData("<mi>i</mi><none/>", OfficeMathKind.Subscript, "x_(i)")]
    [InlineData("<none/><none/>", OfficeMathKind.Identifier, "x")]
    public void MathMlMultiScriptsTreatsNoneAsAnOmittedPostscript(string scripts, OfficeMathKind kind, string plainText) {
        string mathMl = "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mmultiscripts><mi>x</mi>" + scripts + "</mmultiscripts></math>";

        OfficeMathExpression expression = OfficeMathMarkup.FromMathMl(mathMl);

        Assert.Equal(kind, expression.Kind);
        Assert.Equal(plainText, expression.ToPlainText());
    }

    [Fact]
    public void MathMlMultiScriptsPreservesPostscriptAndPrescriptPairs() {
        const string mathMl = "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mmultiscripts><mi>x</mi>" +
            "<mi>i</mi><mi>j</mi><mprescripts/><mi>k</mi><mi>l</mi></mmultiscripts></math>";

        OfficeMathExpression expression = OfficeMathMarkup.FromMathMl(mathMl);

        Assert.Equal(OfficeMathKind.LeftSubSuperscript, expression.Kind);
        Assert.Equal(OfficeMathKind.SubSuperscript, expression.Children[0].Kind);
        Assert.Equal("_(k)^(l)x_(i)^(j)", expression.ToPlainText());
        Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression)));
    }

    [Fact]
    public void UpperOnlyNaryRetainsItsLimitAcrossPortableMarkup() {
        OfficeMathExpression expression = OfficeMath.Nary("∑", OfficeMath.Identifier("x"), upper: OfficeMath.Identifier("n"));

        string mathMl = OfficeMathMarkup.ToMathMl(expression);
        string latex = OfficeMathMarkup.ToLatex(expression);

        Assert.Null(expression.NaryLowerLimit);
        Assert.Equal(OfficeMath.Identifier("n"), expression.NaryUpperLimit);
        Assert.Equal("∑^(n)x", expression.ToPlainText());
        Assert.Contains("<mover>", mathMl, StringComparison.Ordinal);
        Assert.DoesNotContain("<munderover>", mathMl, StringComparison.Ordinal);
        Assert.Equal(@"\sum^{n} {x}", latex);
        Assert.Equal(expression, OfficeMathMarkup.FromMathMl(mathMl));
        Assert.Equal(expression, OfficeMathMarkup.FromLatex(latex));
    }

    [Fact]
    public void MathMlSemanticsIgnoresAnnotationPayloads() {
        const string mathMl = "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><semantics>" +
            "<mrow><mi>x</mi><mo>+</mo><mn>1</mn></mrow>" +
            "<annotation encoding=\"application/x-tex\">duplicated</annotation>" +
            "<annotation-xml encoding=\"application/xml\"><mrow><mi>wrong</mi></mrow></annotation-xml>" +
            "</semantics></math>";

        OfficeMathExpression expression = OfficeMathMarkup.FromMathMl(mathMl);

        Assert.Equal("x+1", expression.ToPlainText());
    }

    [Theory]
    [InlineData(@"\frac{x^2+1}{y}", "(x^(2)+1)/(y)")]
    [InlineData(@"\sqrt[3]{x}", "root[3](x)")]
    [InlineData(@"\left(x+1\right)", "(x+1)")]
    [InlineData(@"\left\langle x\right\rangle", "⟨x⟩")]
    public void LatexParserProducesStructuredExpressions(string latex, string plainText) {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(latex);

        Assert.Equal(plainText, expression.ToPlainText());
        Assert.False(string.IsNullOrWhiteSpace(OfficeMathMarkup.ToMathMl(expression)));
    }

    [Fact]
    public void LatexSerializerSupportsMatricesLimitsAndDecorations() {
        OfficeMathExpression expression = OfficeMath.Row(
            OfficeMath.Nary("∑", OfficeMath.Identifier("x"), OfficeMath.Row(OfficeMath.Identifier("i"), OfficeMath.Operator("="), OfficeMath.Number("0")), OfficeMath.Identifier("n")),
            OfficeMath.Box(OfficeMath.Overbar(OfficeMath.Identifier("v"))),
            OfficeMath.Matrix(1, 2, OfficeMath.Number("1"), OfficeMath.Number("2")));

        string latex = OfficeMathMarkup.ToLatex(expression);

        Assert.Contains(@"\sum_{i = 0}^{n} {x}", latex);
        Assert.Contains(@"\boxed{\overline{v}}", latex);
        Assert.Contains(@"\begin{bmatrix}1&2\end{bmatrix}", latex);
    }

    [Fact]
    public void LatexSerializerOutputRoundTripsFunctionsMatricesAndEquationArrays() {
        OfficeMathExpression[] expressions = {
            OfficeMath.Function("sin", OfficeMath.Superscript(OfficeMath.Identifier("x"), OfficeMath.Number("2"))),
            OfficeMath.Function("custom", OfficeMath.Identifier("z")),
            OfficeMath.Matrix(2, 2, OfficeMath.Number("1"), OfficeMath.Number("2"), OfficeMath.Number("3"), OfficeMath.Number("4")),
            OfficeMath.EquationArray(2, 2, OfficeMath.Identifier("a"), OfficeMath.Identifier("b"), OfficeMath.Identifier("c"), OfficeMath.Identifier("d"))
        };

        Assert.All(expressions, expression =>
            Assert.Equal(expression, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(expression))));
    }

    [Fact]
    public void LatexParserAllowsWhitespaceBeforeScripts() {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex("x ^{2} + y _ i");

        Assert.Equal("x^(2)+y_(i)", expression.ToPlainText());
        Assert.Equal(OfficeMathKind.Superscript, expression.Children[0].Kind);
        Assert.Equal(OfficeMathKind.Subscript, expression.Children[2].Kind);
    }

    [Fact]
    public void LatexParserReadsAuthoredTexSumsSpacingAndDelimitedEnvironments() {
        OfficeMathExpression sum = OfficeMathMarkup.FromLatex(@"\sum_{i=1}^{n} x_i^2");
        Assert.Equal(OfficeMathKind.Nary, sum.Kind);
        Assert.Equal(OfficeMathKind.SubSuperscript, sum.Children[0].Kind);

        Assert.Equal("a\u2009b\u2003c", OfficeMathMarkup.FromLatex(@"a\,b\quad c").ToPlainText());

        OfficeMathExpression matrix = OfficeMathMarkup.FromLatex(@"\begin{pmatrix}1&0\\0&1\end{pmatrix}");
        Assert.Equal(OfficeMathKind.Delimited, matrix.Kind);
        Assert.Equal(("(", ")"), (matrix.Character, matrix.SecondaryCharacter));
        Assert.Equal((2, 2), (matrix.Children[0].RowCount, matrix.Children[0].ColumnCount));

        OfficeMathExpression cases = OfficeMathMarkup.FromLatex(@"\begin{cases}x&x>0\\-x&x\le0\end{cases}");
        Assert.Equal(("{", string.Empty), (cases.Character, cases.SecondaryCharacter));
        Assert.Equal(cases, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(cases)));
    }

    [Theory]
    [InlineData(@"\displaystyle a \cdot b \ne \pm c", "a⋅b≠±c")]
    [InlineData(@"\Gamma \not= \varepsilon \in \mathbb{R}", "Γ≠ε∈ℝ")]
    [InlineData(@"\lfloor x \rfloor \mid \lVert w \rVert", "⌊x⌋∣‖w‖")]
    [InlineData(@"\mathcal{L} \mathbf{A} \boldsymbol{\mu} \mathfrak{g} \textbf{x}", "ℒ𝐀𝝁𝔤𝐱")]
    [InlineData(@"x'' \ldots \cdots \xrightarrow{f}", "x^(″)…⋯→^(f)")]
    [InlineData(@"\mathbf xy \mathrm ab \stackrel{\text{c}}{z}", "𝐱yab𝑧^(c)")]
    [InlineData(@"\hbar\ \{1\} \Rightarrow \langle u \rangle", "ℏ\u00A0{1}⇒⟨u⟩")]
    public void LatexCommandsReadAsTheSymbolTheyName(string latex, string expected) {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(latex);

        Assert.Equal(expected, expression.ToPlainText());
        Assert.Equal(expression, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(expression)));
        Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression)));
    }

    [Theory]
    [InlineData(@"\binom{n}{k} + \dfrac{a}{b} \tfrac12 {a \over b}")]
    [InlineData(@"\hat{y} \vec{v} \bar{x} \widehat{xyz} \overline{x} \underbrace{a+b}_{n} \overbrace{c}^{\text{two}}")]
    [InlineData(@"\sin^2\theta \lim_{x\to0}\frac{\sin x}{x} \operatorname*{arg\,min}_{\theta} 2\cos\left(x\right)")]
    [InlineData(@"\int_0^\infty e^{-x^2}\,dx \sum_{i=1}^{n} x_i \int\limits_a^b")]
    [InlineData(@"\begin{align}a&=b\\[4pt]c&=d\end{align}")]
    [InlineData(@"\begin{equation*}\begin{array}{lr}a&b\\c&d\end{array}\end{equation*}")]
    [InlineData(@"\begin{gather}a\\b\end{gather}")]
    [InlineData(@"\begin{cases}1&x>0\\0&\text{if $x\le 0$}\end{cases}")]
    [InlineData(@"\left[\begin{matrix}1 & 0\\0 & 1\end{matrix}\right] \big( x \big)^2")]
    [InlineData(@"\left\{x \middle| x > 0\right\} 17 \equiv 2 \pmod 5, a \bmod b")]
    [InlineData(@"\color{red}{x} \textcolor[HTML]{0000FF}{\frac{a}{b}} \boxed{x} \substack{a\\b}")]
    [InlineData(@"\textcolor{red}{\left(x\right)} \textcolor{blue}{\left[\begin{matrix}1&0\end{matrix}\right]}")]
    [InlineData(@"\textcolor{red}{\sum}x")]
    [InlineData(@"\sum = x")]
    [InlineData(@"\stackrel{d}{=} \underset{x}{\operatorname{argmin}} \hspace{1cm} x=1 \tag{1}")]
    public void LatexStructuresSurviveLatexAndMathMl(string latex) {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(latex);

        Assert.Equal(expression, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(expression)));
        Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression)));
    }

    [Fact]
    public void ColorCoversOnlyWhatItIsWrittenFor() {
        OfficeMathExpression red = OfficeMath.Identifier("y").WithColor(OfficeColor.Red);
        Assert.Equal(OfficeMath.Row(OfficeMath.Identifier("x"), red), OfficeMathMarkup.FromLatex(@"x\color{red}y\color{blue}"));
        Assert.Equal(OfficeMath.Fraction(OfficeMath.Row(OfficeMath.Identifier("x"), red), OfficeMath.Identifier("z")),
            OfficeMathMarkup.FromLatex(@"x\color{red}y \over z"));
        Assert.Equal(OfficeMath.Row(OfficeMath.Nary("∑", red), red), OfficeMathMarkup.FromLatex(@"\sum \color{red} y y"));
        Assert.Equal(OfficeMath.Superscript(red, OfficeMath.Number("2")), OfficeMathMarkup.FromLatex(@"\color{red}{y}^2"));
        // Each color ends the one before it, however many there are.
        OfficeMathExpression many = OfficeMathMarkup.FromLatex(string.Concat(Enumerable.Repeat(@"\color{red}x\color{blue}y", 3000)));
        Assert.Equal(6000, many.Children.Count);
        Assert.Equal(many, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(many)));

        Assert.Equal(red, OfficeMathMarkup.FromMathMl("<math mathcolor='blue'><mrow><mi mathcolor='red'>y</mi></mrow></math>"));
        Assert.Contains("mathcolor=\"#FF000080\"", OfficeMathMarkup.ToMathMl(OfficeMathMarkup.FromMathMl("<math><mi mathcolor='#FF000080'>y</mi></math>")), StringComparison.Ordinal);
        OfficeMathExpression limits = OfficeMathMarkup.FromMathMl("<math><munderover><mo mathcolor='red'>∑</mo><mi>i</mi><mi>n</mi></munderover></math>");
        Assert.Null(limits.Color);
        Assert.Equal(OfficeColor.Red, limits.Children[0].Children[0].Color);

        string browser = OfficeMathMarkup.ToBrowserMathMl(OfficeMathMarkup.FromLatex(@"\textcolor{red}{\left(x\right)}"), display: true);
        Assert.Contains("<mrow mathcolor=\"#FF0000\"><mo", browser, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(@"a \mathbin{x} b", "lspace=\"0.2222em\" rspace=\"0.2222em\"")]
    [InlineData(@"a \mathrel{R} b", "lspace=\"0.2778em\" rspace=\"0.2778em\"")]
    [InlineData(@"a \mathpunct{:=} b", "lspace=\"0\" rspace=\"0.1667em\"")]
    [InlineData(@"\mathbin{x} b", "lspace=\"0\" rspace=\"0\"")]
    [InlineData(@"a \mathrel{\text{+}} b", "lspace=\"0.2778em\" rspace=\"0.2778em\"")]
    [InlineData(@"1{,}000", "lspace=\"0\" rspace=\"0\"")]
    [InlineData(@"a \mathord{+} b", "lspace=\"0\" rspace=\"0\"")]
    public void TheClassOfASymbolDecidesItsSpace(string latex, string space) {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(latex);

        Assert.Contains(space, OfficeMathMarkup.ToMathMl(expression), StringComparison.Ordinal);
        Assert.Equal(expression, WordMathMarkup.FromOmml(WordMathMarkup.ToOmml(expression)));
    }

    [Fact]
    public void MathMlKeepsWhatIsStatedBesideTheClassOfAnOperator() {
        const string authored = "<mo largeop=\"false\" form=\"infix\" lspace=\"2em\" rspace=\"0.2222em\" data-officeimo-kind=\"binary\">∑</mo>";
        OfficeMathExpression expression = OfficeMathMarkup.FromMathMl("<math>" + authored + "</math>");

        Assert.Equal(("infix", "2em", null, false), (expression.OperatorForm, expression.OperatorLeftSpace, expression.OperatorRightSpace, expression.LargeOperator));
        Assert.Contains(authored, OfficeMathMarkup.ToMathMl(expression), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(@"a \color{red} + b")]
    [InlineData(@"a \textcolor{red}{+} b")]
    public void AColorKeepsTheSpaceOfASign(string latex) {
        OfficeMathRenderOptions options = DrawingMathGlyphConstructionTests.Options();
        Assert.Equal(OfficeMathRenderer.Measure(OfficeMathMarkup.FromLatex("a + b"), options).Width, OfficeMathRenderer.Measure(OfficeMathMarkup.FromLatex(latex), options).Width, 6);
    }

    // Formulas of every node kind in every other catch what a table of examples misses.
    [Fact]
    public void GeneratedFormulasSurviveMarkupAndAreLaidOutOnce() {
        var generator = new MathExpressionGenerator(5017);
        OfficeMathRenderOptions options = DrawingMathGlyphConstructionTests.Options();
        int painted = 0;
        options.TokenPaintText = _ => { painted++; return null; };
        for (int index = 0; index < 400; index++) {
            OfficeMathExpression expression = generator.Next(4);
            string latex = OfficeMathMarkup.ToLatex(expression), mathMl = OfficeMathMarkup.ToMathMl(expression);
            Assert.True(Signs(Flat(expression)).Equals(Flat(OfficeMathMarkup.FromLatex(latex))), index + ": " + latex);
            Assert.True(Flat(expression).Equals(Flat(OfficeMathMarkup.FromMathMl(mathMl))), index + ": " + mathMl);

            string browser = OfficeMathMarkup.ToBrowserMathMl(expression, display: false);
            Assert.Equal(browser, OfficeMathMarkup.ToBrowserMathMl(expression, display: false, browser.Length));

            OfficeMathExpression office = WordMathMarkup.FromOmml(WordMathMarkup.ToOmml(expression));
            Assert.True(OfficeForm(expression).Equals(OfficeForm(office)), index + ": " + OfficeMathMarkup.ToLatex(OfficeForm(office)) + " instead of " + OfficeMathMarkup.ToLatex(OfficeForm(expression)));

            // The spaces written in MathML are those of the drawing, also for a reader that doesn't know the classes.
            string plainMathMl = System.Text.RegularExpressions.Regex.Replace(mathMl, "(<mo[^>]*) data-officeimo-kind=\"[^\"]*\"", "$1");
            Assert.True(SameWidth(expression, OfficeMathMarkup.FromMathMl(plainMathMl), 0.05D), index + ": spaces " + latex);
            // Neither colors nor the runs a document splits its text into change where the signs stand.
            string omml = WordMathMarkup.ToOmml(expression);
            Assert.True(SameWidth(office, WordMathMarkup.FromOmml(WordMathMarkup.ToOmml(Uncolored(expression)))), index + ": colors " + latex);
            Assert.True(SameWidth(WordMathMarkup.FromOmml(ForeignRuns(omml, split: false)), WordMathMarkup.FromOmml(ForeignRuns(omml, split: true))), index + ": runs " + latex);

            painted = 0;
            OfficeMathRenderer.Render(expression, options);
            Assert.True(painted <= CountNodes(expression), index + ": " + painted + " " + latex);
        }
        // The rule of this root ends exactly at the edge of the drawing.
        OfficeMathRenderer.Render(OfficeMathMarkup.FromLatex(@"] ) \sqrt[3]{\operatorname{abc}}"), options);

        bool SameWidth(OfficeMathExpression first, OfficeMathExpression second, double tolerance = 0.0001D) =>
            Math.Abs(OfficeMathRenderer.Measure(first, options).Width - OfficeMathRenderer.Measure(second, options).Width) < tolerance;
        static OfficeMathExpression Uncolored(OfficeMathExpression expression) =>
            expression.WithStructure(expression.Children.Select(Uncolored), expression.LayoutHint).WithColor(null);
        // The runs of another application, which say nothing about their tokens and may hold one character each.
        static string ForeignRuns(string omml, bool split) {
            XElement root = XElement.Parse(omml, LoadOptions.PreserveWhitespace);
            foreach (XElement run in root.Descendants().Where(element => element.Name.LocalName == "r").ToArray()) {
                run.Attributes().Remove();
                XElement text = run.Elements().Single(element => element.Name.LocalName == "t");
                if (!split || text.Value.Length < 2 || run.Descendants().Any(element => element.Name.LocalName == "nor") || text.Value.Any(char.IsSurrogate)) continue;
                run.ReplaceWith(text.Value.Select(character => {
                    var part = new XElement(run);
                    part.Elements().Single(element => element.Name.LocalName == "t").Value = character.ToString();
                    return part;
                }));
            }
            return root.ToString(SaveOptions.DisableFormatting);
        }

        // The place in a row doesn't change what a nested row says.
        static OfficeMathExpression Flat(OfficeMathExpression expression) {
            OfficeMathExpression[] children = expression.Children.Select(Flat).ToArray();
            if (expression.Kind != OfficeMathKind.Row) return expression.WithStructure(children, expression.LayoutHint);
            children = children.SelectMany(child => child.Kind == OfficeMathKind.Row && child.Color == null ? child.Children : new[] { child }).ToArray();
            return children.Length == 1 && expression.Color == null ? children[0] : expression.WithStructure(children, expression.LayoutHint);
        }
        // TeX reads a sign that follows another operator as the sign of a number.
        static OfficeMathExpression Signs(OfficeMathExpression expression) {
            OfficeMathExpression[] children = expression.Children.Select(Signs).ToArray();
            OfficeMathExpression? before = null;
            for (int index = 0; expression.Kind == OfficeMathKind.Row && index < children.Length; index++) {
                if (children[index].Text is "\u00A0" or "\u2009") continue;
                if (before != null && Leads(before)) children[index] = Sign(children[index]);
                before = children[index];
            }
            return expression.WithStructure(children, expression.LayoutHint);
        }
        static OfficeMathExpression Sign(OfficeMathExpression expression) => OfficeMathOperatorSpacing.KeepsSpace(expression)
            ? expression.WithStructure(expression.Children.Select((child, index) => index == 0 ? Sign(child) : child).ToArray(), expression.LayoutHint)
            : expression is { Kind: OfficeMathKind.Operator, Text: "+" or "−", LayoutHint: OfficeMathLayoutHint.None } ? expression.WithLayoutHint(OfficeMathLayoutHint.Unspaced) : expression;
        static bool Leads(OfficeMathExpression before) {
            if (before.Kind == OfficeMathKind.Nary) return before.Children[0].Text == "";
            for (bool scripted = false; before.Kind is OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit or OfficeMathKind.Superscript or OfficeMathKind.Subscript or OfficeMathKind.SubSuperscript; before = before.Children[0]) {
                bool scripts = before.Kind is not (OfficeMathKind.UpperLimit or OfficeMathKind.LowerLimit);
                // Scripts on scripts need braces, which make an ordinary symbol of their base.
                if (scripted && scripts) return false;
                scripted = scripts;
            }
            return before is { Kind: OfficeMathKind.Operator, Text: not ("\u2032" or "/" or ")"), LayoutHint: not OfficeMathLayoutHint.Unspaced };
        }
        // What a formula shows in Word: every sign has a color of its own.
        static OfficeMathExpression OfficeForm(OfficeMathExpression expression) => Flat(Paint(expression, null));
        static OfficeMathExpression Paint(OfficeMathExpression expression, OfficeColor? color) {
            color = expression.Color ?? color;
            OfficeMathExpression painted = expression.WithStructure(expression.Children.Select(child => Paint(child, color)), expression.LayoutHint);
            // Office Math has no empty degrees and limits, signs of a run keep their size, and a matrix has its brackets around it.
            if (expression.Kind == OfficeMathKind.Radical && painted.Children.Count == 2 && painted.Children[1].ToPlainText().Length == 0) painted = OfficeMath.Radical(painted.Children[0]);
            if (expression.Kind == OfficeMathKind.Nary) {
                OfficeMathExpression? lower = Limit(painted.NaryLowerLimit), upper = Limit(painted.NaryUpperLimit);
                painted = OfficeMath.Nary(painted.Character!, painted.Children[0], lower, upper)
                    .WithLayoutHint(lower == null && upper == null ? OfficeMathLayoutHint.None : painted.LayoutHint);
            }
            if (expression.Kind == OfficeMathKind.Delimited && expression.Character == "[" && expression.SecondaryCharacter == "]" &&
                painted.Children[0] is { Kind: OfficeMathKind.Matrix, ColumnAlignment: "ccc" or "cc" } matrix && matrix.Color == color) painted = matrix.WithColumnAlignment(null);
            if (expression.Kind == OfficeMathKind.Operator) painted = painted.WithStretchy(null);
            return painted.WithColor(DrawsNothing(expression) ? null : color);
        }
        static OfficeMathExpression? Limit(OfficeMathExpression? limit) => limit?.ToPlainText().Length > 0 ? limit : null;
        static bool DrawsNothing(OfficeMathExpression expression) => expression.Text?.Length == 0 || expression.Kind is OfficeMathKind.Row or OfficeMathKind.Superscript
            or OfficeMathKind.Subscript or OfficeMathKind.SubSuperscript or OfficeMathKind.LeftSubSuperscript or OfficeMathKind.LowerLimit or OfficeMathKind.UpperLimit
            or OfficeMathKind.Phantom or OfficeMathKind.EquationArray;
        // The separators of a list are signs without a node.
        static int CountNodes(OfficeMathExpression expression) =>
            (expression.Kind == OfficeMathKind.DelimiterList ? expression.Children.Count : 1) + expression.Children.Sum(CountNodes);
    }

    [Theory]
    [InlineData(@"\cancelto{0}{x}")]
    [InlineData(@"\smash[c]{x}")]
    [InlineData(@"\vcenter{x}")]
    [InlineData(@"\cfrac[l]{a}{b}")]
    [InlineData(@"\genfrac{(}{)}{2pt}{}{a}{b}")]
    [InlineData(@"\color[HTML]{FF000080}{x}")]
    [InlineData(@"x + \unknowncommand")]
    [InlineData(@"\begin{unknownenv}x\end{unknownenv}")]
    [InlineData(@"\begin{array}{c|c}a&b\end{array}")]
    [InlineData(@"\frac{a}")]
    [InlineData(@"\left( x")]
    public void LatexThatCannotBeReadIsRefused(string latex) {
        Assert.Throws<FormatException>(() => OfficeMathMarkup.FromLatex(latex));
    }

    [Fact]
    public void LatexParserAcceptsLegacyOfficeImoKindCommands() {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(
            @"\officeimoidentifier{x}+\officeimonumber{42}+\officeimooperator{≈}+\officeimofunction{sin}{y}");

        Assert.Equal(OfficeMathKind.Identifier, expression.Children[0].Kind);
        Assert.Equal(OfficeMathKind.Number, expression.Children[2].Kind);
        Assert.Equal(OfficeMathKind.Operator, expression.Children[4].Kind);
        Assert.Equal(OfficeMathKind.Function, expression.Children[6].Kind);
        Assert.Equal("x+42+≈+sin(y)", expression.ToPlainText());
    }

    [Fact]
    public void LatexGreekCommandsRemainIdentifiersInScriptsAndMathMl() {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(@"\alpha_i+\beta");

        Assert.Equal(OfficeMathKind.Subscript, expression.Children[0].Kind);
        Assert.Equal(OfficeMathKind.Identifier, expression.Children[0].Children[0].Kind);
        Assert.Equal(OfficeMathKind.Operator, expression.Children[1].Kind);
        Assert.Equal(OfficeMathKind.Identifier, expression.Children[2].Kind);
        string mathMl = OfficeMathMarkup.ToMathMl(expression);
        Assert.Contains("<mi>α</mi>", mathMl, StringComparison.Ordinal);
        Assert.Contains("<mi>β</mi>", mathMl, StringComparison.Ordinal);
    }

    [Fact]
    public void TextCaseTransformationKeepsSentenceAndWordContextAcrossMathTokens() {
        OfficeMathExpression sentence = OfficeMath.Row(
            OfficeMath.Text("hello "),
            OfficeMath.Identifier("world"));
        OfficeMathExpression word = OfficeMath.Row(
            OfficeMath.Text("hel"),
            OfficeMath.Identifier("lo"));

        OfficeMathExpression transformedSentence = sentence.TransformTextCase(OfficeTextCase.SentenceCase, CultureInfo.InvariantCulture);
        OfficeMathExpression transformedWord = word.TransformTextCase(OfficeTextCase.Capitalize, CultureInfo.InvariantCulture);

        Assert.Equal("Hello world", transformedSentence.ToPlainText());
        Assert.Equal("Hello", transformedWord.ToPlainText());
        Assert.Equal("Hello ", transformedSentence.Children[0].Text);
        Assert.Equal("world", transformedSentence.Children[1].Text);
    }

    [Fact]
    public void TextCaseTransformationTreatsStructuralMathNodesAsContextBoundaries() {
        OfficeMathExpression expression = OfficeMath.Row(
            OfficeMath.Text("hello"),
            OfficeMath.Fraction(OfficeMath.Number("1"), OfficeMath.Number("2")),
            OfficeMath.Text("world"));

        OfficeMathExpression transformed = expression.TransformTextCase(
            OfficeTextCase.Capitalize,
            CultureInfo.InvariantCulture);

        Assert.Equal("Hello(1)/(2)World", transformed.ToPlainText());
        Assert.Equal("Hello", transformed.Children[0].Text);
        Assert.Equal(OfficeMathKind.Fraction, transformed.Children[1].Kind);
        Assert.Equal("World", transformed.Children[2].Text);
    }

    [Fact]
    public void LatexSerializerEscapesTextWithoutTurningItIntoScripts() {
        OfficeMathExpression expression = OfficeMath.Text(@"literal x_y^z\{#%&$~}");
        string latex = OfficeMathMarkup.ToLatex(expression);

        Assert.Contains(@"\text{literal x\_y\^z\backslash \{\#\%\&\$\textasciitilde \}}", latex, StringComparison.Ordinal);
        Assert.Equal(expression, OfficeMathMarkup.FromLatex(latex));
    }

    [Fact]
    public void LatexSerializerLosslesslyEscapesAuthoredTokenKindsAndFunctionNames() {
        OfficeMathExpression[] expressions = {
            OfficeMath.Identifier("x_y"),
            OfficeMath.Identifier("123"),
            OfficeMath.Identifier("x y"),
            OfficeMath.Number("-1.5e+2"),
            OfficeMath.Number("NaN"),
            OfficeMath.Number("1 2"),
            OfficeMath.Operator("=>"),
            OfficeMath.Operator("_"),
            OfficeMath.Operator("∑"),
            OfficeMath.Operator("α"),
            OfficeMath.Operator("&"),
            OfficeMath.Operator("%"),
            OfficeMath.Operator("#"),
            OfficeMath.Operator("$"),
            OfficeMath.Operator("~"),
            OfficeMath.Operator("\\"),
            OfficeMath.Operator("{"),
            OfficeMath.Operator("}"),
            OfficeMath.Function("log_2", OfficeMath.Identifier("x")),
            OfficeMath.Function("sum", OfficeMath.Identifier("x")),
            OfficeMath.Function("custom", OfficeMath.Identifier("x")),
            OfficeMath.Function("log base", OfficeMath.Identifier("x")),
            OfficeMath.Matrix(1, 1, OfficeMath.Operator("&"))
        };

        Assert.All(expressions, expression => {
            string latex = OfficeMathMarkup.ToLatex(expression);
            Assert.DoesNotContain("officeimo", latex, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(expression, OfficeMathMarkup.FromLatex(latex));
        });
    }

    [Fact]
    public void LatexRowsKeepAdjacentTokenKindsSeparate() {
        OfficeMathExpression expression = OfficeMath.Row(
            OfficeMath.Identifier("x"),
            OfficeMath.Number("2"),
            OfficeMath.Identifier("y"),
            OfficeMath.Identifier("z"));

        Assert.Equal(expression, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(expression)));
    }

    [Fact]
    public void LatexAdvancedStructuresUseStandardRenderableConstructs() {
        OfficeMathExpression[] expressions = {
            OfficeMath.DelimiterList("[", "]", ";", OfficeMath.Identifier("a"), OfficeMath.Identifier("b")),
            OfficeMath.Accent(OfficeMath.Identifier("x"), "★"),
            OfficeMath.Accent(OfficeMath.Operator("="), "two words"),
            OfficeMath.StretchStack(OfficeMath.Identifier("x"), OfficeMath.Identifier("y")),
            OfficeMath.SlashedFraction(OfficeMath.Identifier("a"), OfficeMath.Identifier("b")),
            OfficeMath.LeftSubSuperscript(OfficeMath.Identifier("T"), OfficeMath.Identifier("i"), OfficeMath.Identifier("j")),
            OfficeMath.Delimited(OfficeMath.Identifier("x"), "⟨", "⟩")
        };

        Assert.All(expressions, expression => {
            string latex = OfficeMathMarkup.ToLatex(expression);
            Assert.DoesNotContain("delimiterlist", latex, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("officeimostretchstack", latex, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain(@"\accent{", latex, StringComparison.Ordinal);
            Assert.DoesNotContain(@"\vcenter", latex, StringComparison.Ordinal);
            Assert.DoesNotContain(@"\sfrac", latex, StringComparison.Ordinal);
            Assert.DoesNotContain(@"\prescript", latex, StringComparison.Ordinal);
            Assert.Equal(expression, OfficeMathMarkup.FromLatex(latex));
        });
    }

    [Fact]
    public void PortableMarkupRoundTripsAdvancedSharedMathStructures() {
        OfficeMathExpression[] expressions = {
            OfficeMath.LeftSubSuperscript(OfficeMath.Identifier("T"), OfficeMath.Identifier("i"), OfficeMath.Identifier("j")),
            OfficeMath.LowerLimit(OfficeMath.Identifier("lim"), OfficeMath.Identifier("x")),
            OfficeMath.UpperLimit(OfficeMath.Identifier("max"), OfficeMath.Identifier("n")),
            OfficeMath.SlashedFraction(OfficeMath.Identifier("a"), OfficeMath.Identifier("b")),
            OfficeMath.Stack(OfficeMath.Identifier("a"), OfficeMath.Identifier("b")),
            OfficeMath.StretchStack(OfficeMath.Identifier("x"), OfficeMath.Identifier("y")),
            OfficeMath.DelimiterList("[", "]", ";", OfficeMath.Identifier("a"), OfficeMath.Identifier("b"))
        };

        Assert.All(expressions, expression => {
            Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression)));
            Assert.Equal(expression, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(expression)));
            OfficeMathLayoutMetrics metrics = OfficeMathRenderer.Measure(expression);
            Assert.True(metrics.Width > 0D);
            Assert.True(metrics.Height > 0D);
        });
    }

    [Fact]
    public void PortableMathParsersRejectExcessiveNestingWithStableCode() {
        string latex = new string('{', 20) + "x" + new string('}', 20);
        OfficeMathParseException latexError = Assert.Throws<OfficeMathParseException>(() => OfficeMathMarkup.FromLatex(latex, 8));
        string mathMl = "<math xmlns=\"http://www.w3.org/1998/Math/MathML\">" +
            string.Concat(Enumerable.Repeat("<mrow>", 20)) + "<mi>x</mi>" +
            string.Concat(Enumerable.Repeat("</mrow>", 20)) + "</math>";
        OfficeMathParseException mathMlError = Assert.Throws<OfficeMathParseException>(() => OfficeMathMarkup.FromMathMl(mathMl, 8));

        Assert.Equal("DRAWING_MATH_DEPTH", latexError.Code);
        Assert.Equal("DRAWING_MATH_DEPTH", mathMlError.Code);
    }

    [Fact]
    public void LatexParserCountsNestingInUnbracedOperands() {
        foreach (string command in new[] { @"\sum ", @"\not " }) {
            string latex = string.Concat(Enumerable.Repeat(command, 16)) + "x";
            OfficeMathParseException error = Assert.Throws<OfficeMathParseException>(() => OfficeMathMarkup.FromLatex(latex, 8));
            Assert.Equal("DRAWING_MATH_DEPTH", error.Code);
        }
    }

    // Work that doubles with every level would not end here.
    [Fact]
    public void NestedListsAndStacksAreReadOnce() {
        OfficeMathExpression expression = OfficeMath.Identifier("x");
        for (int level = 0; level < 25; level++) expression = OfficeMath.Stack(OfficeMath.DelimiterList("(", ")", ",", expression, OfficeMath.Identifier("y")));

        Assert.Equal(expression, OfficeMathMarkup.FromMathMl(OfficeMathMarkup.ToMathMl(expression)));
    }

    [Fact]
    public void LatexRoundTripsNestedDelimiterPairs() {
        OfficeMathExpression expression = OfficeMath.Delimited(
            OfficeMath.Row(
                OfficeMath.Identifier("x"),
                OfficeMath.Operator("+"),
                OfficeMath.Delimited(OfficeMath.Identifier("y"), "[", "]")),
            "(", ")");

        Assert.Equal(expression, OfficeMathMarkup.FromLatex(OfficeMathMarkup.ToLatex(expression)));
    }

    [Fact]
    public void MathRendererBuildsTightlySizedVectorScene() {
        OfficeMathExpression expression = OfficeMath.Row(
            OfficeMath.Fraction(OfficeMath.Number("1"), OfficeMath.Number("2")),
            OfficeMath.Operator("+"),
            OfficeMath.Radical(OfficeMath.Superscript(OfficeMath.Identifier("x"), OfficeMath.Number("2"))));

        OfficeMathLayoutMetrics measured = OfficeMathRenderer.Measure(expression);
        OfficeDrawing drawing = OfficeMathRenderer.Render(expression, new OfficeMathRenderOptions { Padding = 4, BackgroundColor = OfficeColor.White });

        Assert.True(measured.Width > 20);
        Assert.True(measured.Height > 20);
        Assert.Equal(measured.Width + 8, drawing.Width, 6);
        Assert.Equal(measured.Height + 8, drawing.Height, 6);
        Assert.Contains(drawing.Elements, element => element is OfficeDrawingText);
        Assert.Contains(drawing.Elements, element => element is OfficeDrawingShape);
    }

    [Fact]
    public void LimitsBesideAnIntegralStandAboveAndBelowItsBaselineWithoutAMathFont() {
        OfficeDrawingText[] texts = OfficeMathRenderer.Render(OfficeMathMarkup.FromLatex(@"\int_0^1 x")).Elements.OfType<OfficeDrawingText>().ToArray();
        OfficeDrawingText sign = Assert.Single(texts, text => text.Text == "∫"), lower = Assert.Single(texts, text => text.Text == "0"), upper = Assert.Single(texts, text => text.Text == "1");

        Assert.True(lower.Y + lower.Height > sign.Y + sign.Height);
        Assert.True(upper.Y + upper.Height < lower.Y + lower.Height / 2);
    }

    [Fact]
    public void MathRendererRasterizesTightlyMeasuredNarrowGlyphs() {
        OfficeDrawing drawing = OfficeMathRenderer.Render(
            OfficeMath.Row(OfficeMath.Identifier("a"), OfficeMath.Identifier("b")),
            new OfficeMathRenderOptions {
                Font = new OfficeFontInfo("Arial", 20),
                Padding = 2,
                BackgroundColor = OfficeColor.White
            });

        Assert.All(drawing.Elements.OfType<OfficeDrawingText>(), text => {
            Assert.Equal(OfficeTextOverflowBehavior.Clip, text.OverflowBehavior);
            Assert.Equal(text.Width, text.TextAdvanceWidth);
        });

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, scale: 2);
        int paintedPixels = 0;
        for (int y = 0; y < raster.Height; y++) {
            for (int x = 0; x < raster.Width; x++) {
                OfficeColor pixel = raster.GetPixel(x, y);
                if (pixel.R < 245 || pixel.G < 245 || pixel.B < 245) paintedPixels++;
            }
        }

        Assert.True(paintedPixels > 20, $"Expected narrow math glyphs to paint, but found only {paintedPixels} non-white pixels.");
    }

    [Fact]
    public void MathRendererRetainsPhantomSpaceWithoutPaintingItsContent() {
        OfficeMathExpression visible = OfficeMath.Identifier("wide");
        OfficeMathExpression phantom = OfficeMath.Phantom(visible);

        OfficeMathLayoutMetrics visibleMetrics = OfficeMathRenderer.Measure(visible);
        OfficeMathLayoutMetrics phantomMetrics = OfficeMathRenderer.Measure(phantom);
        OfficeDrawing drawing = OfficeMathRenderer.Render(phantom);

        Assert.Equal(visibleMetrics.Width, phantomMetrics.Width, 6);
        Assert.Equal(visibleMetrics.Height, phantomMetrics.Height, 6);
        Assert.Empty(drawing.Elements);
    }

    [Theory]
    [InlineData(@"\cancel{x}", "<menclose notation=\"updiagonalstrike\"><mi>x</mi></menclose>", "strikeBLTR")]
    [InlineData(@"\bcancel{x}", "<menclose notation=\"downdiagonalstrike\"><mi>x</mi></menclose>", "strikeTLBR")]
    [InlineData(@"\xcancel{x}", "<menclose notation=\"updiagonalstrike downdiagonalstrike\"><mi>x</mi></menclose>", "strikeBLTR strikeTLBR")]
    [InlineData(@"\hphantom{x}", "<mpadded height=\"0\" depth=\"0\"><mphantom><mi>x</mi></mphantom></mpadded>", "zeroAsc zeroDesc")]
    [InlineData(@"\vphantom{x}", "<mpadded width=\"0\"><mphantom><mi>x</mi></mphantom></mpadded>", "zeroWid")]
    [InlineData(@"\smash{x}", "<mpadded height=\"0\" depth=\"0\"><mi>x</mi></mpadded>", "zeroAsc zeroDesc")]
    [InlineData(@"\smash[t]{x}", "<mpadded height=\"0\"><mi>x</mi></mpadded>", "zeroAsc")]
    [InlineData(@"\smash[b]{x}", "<mpadded depth=\"0\"><mi>x</mi></mpadded>", "zeroDesc")]
    public void StrikesAndPartialPhantomsAreTheSameInEveryMarkup(string latex, string mathMl, string properties) {
        OfficeMathExpression expression = OfficeMathMarkup.FromLatex(latex);

        Assert.Equal(latex, OfficeMathMarkup.ToLatex(expression));
        Assert.Contains(mathMl, OfficeMathMarkup.ToMathMl(expression), StringComparison.Ordinal);
        Assert.Equal(expression, OfficeMathMarkup.FromMathMl("<math>" + mathMl + "</math>"));
        string omml = WordMathMarkup.ToOmml(expression);
        Assert.Equal(expression, WordMathMarkup.FromOmml(omml));
        Assert.Equal(properties.Split(' '), XElement.Parse(omml).Descendants().Select(element => element.Name.LocalName).Where(name => name.StartsWith("strike", StringComparison.Ordinal) || name.StartsWith("zero", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData("height='0height' depth='0%'", @"\smash{x}")]
    [InlineData("height='+0height' depth='-0'", "x")]
    public void PaddingWithASignChangesASizeInsteadOfSettingIt(string attributes, string latex) =>
        Assert.Equal(OfficeMathMarkup.FromLatex(latex), OfficeMathMarkup.FromMathMl("<math><mpadded " + attributes + "><mi>x</mi></mpadded></math>"));

    [Fact]
    public void AStrikeJoinsTheCornersOfItsContentInItsOwnColor() {
        OfficeMathRenderOptions options = DrawingMathGlyphConstructionTests.Options();
        OfficeMathLayoutMetrics plain = OfficeMathRenderer.Measure(OfficeMathMarkup.FromLatex("x+1"), options);
        OfficeDrawing drawing = OfficeMathRenderer.Render(OfficeMathMarkup.FromLatex(@"\color{red}{\cancel{\color{blue}{x+1}}}"), options);

        OfficeDrawingShape strike = Assert.Single(drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Equal(OfficeColor.Red, strike.Shape.StrokeColor);
        Assert.Equal(plain.Width, strike.Shape.Width, 6);
        Assert.Equal(plain.Height, strike.Shape.Height, 6);
        // The line rises: it starts at the lower left corner.
        Assert.Equal(0D, strike.Shape.Points[0].X, 6);
        Assert.Equal(plain.Height, strike.Shape.Points[0].Y, 6);
        Assert.All(drawing.Elements.OfType<OfficeDrawingText>(), text => Assert.Equal(OfficeColor.Blue, text.Color));
    }

    [Fact]
    public void PartialPhantomsTakeOnlyTheirPartOfTheSpace() {
        OfficeMathRenderOptions options = DrawingMathGlyphConstructionTests.Options();
        OfficeMathLayoutMetrics Measure(string latex) => OfficeMathRenderer.Measure(OfficeMathMarkup.FromLatex(latex), options);
        OfficeMathLayoutMetrics x = Measure("x"), tall = Measure(@"\frac{a}{b}"), beside = Measure(@"x\frac{a}{b}");

        Assert.Equal((beside.Width, x.Height), (Measure(@"x\hphantom{\frac{a}{b}}").Width, Measure(@"x\hphantom{\frac{a}{b}}").Height));
        Assert.Equal((x.Width, beside.Height), (Measure(@"x\vphantom{\frac{a}{b}}").Width, Measure(@"x\vphantom{\frac{a}{b}}").Height));
        // A root grows with its content, but not with what is smashed in it.
        Assert.Equal(Measure(@"\sqrt{x\hphantom{\frac{a}{b}}}").Width, Measure(@"\sqrt{x\smash{\frac{a}{b}}}").Width);
        // The drawing still holds what stands out of a smash.
        OfficeDrawing drawing = OfficeMathRenderer.Render(OfficeMathMarkup.FromLatex(@"\smash{\frac{a}{b}}"), options);
        Assert.Equal(tall.Height, drawing.Height, 6);
        Assert.Equal(2, drawing.Elements.OfType<OfficeDrawingText>().Count());
        Assert.All(drawing.Elements.OfType<OfficeDrawingText>(), text => Assert.True(text.Y >= 0D && text.Y + text.Height <= drawing.Height));
    }

    [Fact]
    public void MatrixRowsReserveAlignedAscentAndDescent() {
        OfficeMathExpression expression = OfficeMath.EquationArray(
            1,
            2,
            OfficeMath.UpperLimit(OfficeMath.Identifier("max"), OfficeMath.Identifier("n")),
            OfficeMath.LowerLimit(OfficeMath.Identifier("lim"), OfficeMath.Identifier("x")));

        OfficeDrawing drawing = OfficeMathRenderer.Render(expression, new OfficeMathRenderOptions { Padding = 0 });

        Assert.All(drawing.Elements.OfType<OfficeDrawingText>(), text => {
            Assert.True(text.Y >= -0.000001D);
            Assert.True(text.Y + text.Height <= drawing.Height + 0.000001D);
        });
    }
}
