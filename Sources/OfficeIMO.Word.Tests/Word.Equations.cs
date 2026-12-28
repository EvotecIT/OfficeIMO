using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using SharedMath = OfficeIMO.Drawing.OfficeMath;
using M = DocumentFormat.OpenXml.Math;
using W14 = DocumentFormat.OpenXml.Office2010.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains equation tests.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_CreatingWordDocumentWithEquation() {
            var filePath = Path.Combine(_directoryWithFiles, "CreatedWithEquation.docx");
            using (var document = WordDocument.Create(filePath)) {
                const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara>";
                document.AddEquation(omml);
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.Single(document.Equations);
            }
        }

        [Fact]
        public void RetainedEquationStaysEditableWhenItsParagraphRangeIsCreated() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddEquation(SharedMath.Identifier("x")).Paragraph;
            WordEquation equation = Assert.IsType<WordEquation>(paragraph.Equation);

            _ = paragraph.IsFirstRun;
            _ = paragraph.GetRange();
            equation.Text = "y";

            using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal("y", Assert.Single(reopened.Equations).Text);
        }

        [Fact]
        public void Test_CreatingWordDocumentWithExponentEquation() {
            var filePath = Path.Combine(_directoryWithFiles, "CreatedWithExponentEquation.docx");
            using (var document = WordDocument.Create(filePath)) {
                const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara>";
                document.AddEquation(omml);
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.Single(document.Equations);
            }
        }

        [Fact]
        public void Test_CreatingWordDocumentWithIntegralEquation() {
            var filePath = Path.Combine(_directoryWithFiles, "CreatedWithIntegralEquation.docx");
            using (var document = WordDocument.Create(filePath)) {
                const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:nary><m:naryPr><m:chr m:val=\"\u222B\"/></m:naryPr><m:sub/><m:sup/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary></m:oMath></m:oMathPara>";
                document.AddEquation(omml);
                document.Save();
            }

            using (var document = WordDocument.Load(filePath)) {
                Assert.Single(document.Equations);
            }
        }

        [Fact]
        public void AddEquation_RejectsElementsOutsideOfficeMath() {
            using var document = WordDocument.Create();
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:int><m:e><m:r><m:t>x</m:t></m:r></m:e></m:int></m:oMath></m:oMathPara>";
            ArgumentException error = Assert.Throws<ArgumentException>(() => document.AddEquation(omml));
            Assert.Contains("<m:int>", error.Message);
            Assert.Empty(document.Equations);
        }

        [Fact]
        public void SharedMathModelAuthorsEditableOmmlAndRoundTripsWithoutAnotherDependency() {
            OfficeMathExpression expression = SharedMath.Row(
                SharedMath.Fraction(SharedMath.Identifier("a"), SharedMath.Number("2")),
                SharedMath.Operator("+"),
                SharedMath.Radical(SharedMath.Identifier("x")));
            using WordDocument document = WordDocument.Create();

            document.AddEquation(expression);
            WordEquation equation = Assert.Single(document.Equations);

            Assert.Equal(expression, equation.ToExpression());
            Assert.Contains("<m:f>", equation.Omml, StringComparison.Ordinal);
            Assert.Contains("<m:rad>", equation.Omml, StringComparison.Ordinal);
            Assert.Contains("<m:radPr><m:degHide m:val=\"1\" /></m:radPr>", equation.Omml, StringComparison.Ordinal);
            Assert.Equal("\\frac{a}{2} + \\sqrt{x}", OfficeMathMarkup.ToLatex(equation.ToExpression()));
            Assert.NotEmpty(equation.ToDrawing().Elements);
            Assert.Equal(expression, WordMathMarkup.FromOmml(WordMathMarkup.ToOmml(expression, display: true)));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void GeneratedOmmlPreservesAuthoredTokenKindsExactly() {
            OfficeMathExpression expression = SharedMath.Row(
                SharedMath.Identifier("x2"),
                SharedMath.Number("NaN"),
                SharedMath.Operator("["),
                SharedMath.Text("word"),
                SharedMath.Operator("]"),
                SharedMath.Operator("custom"));

            string omml = WordMathMarkup.ToOmml(expression, display: true);

            Assert.Contains("oim:kind", omml, StringComparison.Ordinal);
            Assert.Equal(expression, WordMathMarkup.FromOmml(omml));
            using WordDocument document = WordDocument.Create();
            document.AddEquation(expression);
            Assert.Equal(expression, Assert.Single(document.Equations).ToExpression());
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void SharedMathModelCanReplaceExistingWordEquationStructure() {
            const string omml = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);
            OfficeMathExpression replacement = SharedMath.Matrix(2, 2,
                SharedMath.Number("1"), SharedMath.Number("0"),
                SharedMath.Number("0"), SharedMath.Number("1"));

            WordEquation equation = Assert.Single(document.Equations).Expression(replacement);

            Assert.Equal(replacement, equation.ToExpression());
            Assert.Contains("<m:m>", equation.Omml, StringComparison.Ordinal);
            Assert.Equal(4, equation.ToExpression().Children.Count);
            Assert.Empty(document.ValidateDocument());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void SharedMathReplacementKeepsLegacyEqFieldAtItsInlinePosition(bool complexField) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            paragraph.Edit(p => {
                p.Append(new Run(new Text("before ") { Space = SpaceProcessingModeValues.Preserve }));
                if (complexField) {
                    p.Append(
                        new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                        new Run(new FieldCode(" EQ x ") { Space = SpaceProcessingModeValues.Preserve }),
                        new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                        new Run(new Text("old")),
                        new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
                } else {
                    var field = new SimpleField { Instruction = " EQ x " };
                    field.Append(new Run(new Text("old")));
                    p.Append(field);
                }
                p.Append(new Run(new Text(" after") { Space = SpaceProcessingModeValues.Preserve }));
            });

            WordEquation equation = Assert.Single(document.Equations);
            WordEquation returned = equation.Expression(SharedMath.Identifier("x"));

            Paragraph updated = paragraph.Xml();
            OpenXmlElement[] children = updated.ChildElements.ToArray();
            int before = Array.FindIndex(children, child => child.Descendants<Text>().Any(text => text.Text == "before "));
            int math = Array.FindIndex(children, child => child is M.OfficeMath);
            int after = Array.FindIndex(children, child => child.Descendants<Text>().Any(text => text.Text == " after"));
            Assert.True(before < math && math < after);
            Assert.Equal("before x after", string.Concat(updated.Descendants()
                .Where(descendant => descendant.LocalName == "t")
                .Select(descendant => descendant.InnerText)));
            Assert.Same(equation, returned);
            Assert.Equal(WordEquationRepresentation.Omml, equation.Representation);
            Assert.Equal(SharedMath.Identifier("x"), equation.ToExpression());
            Assert.Null(equation.FieldInstruction);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void EquationArrayColumnsRoundTripThroughWordsAmpersandMarkers() {
            // The second cell holds a real ampersand, on its own and inside text.
            OfficeMathExpression expression = SharedMath.EquationArray(2, 2,
                SharedMath.Identifier("left"), SharedMath.Row(SharedMath.Text("R&D"), SharedMath.Operator("&"), SharedMath.Identifier("x")),
                SharedMath.Identifier("next"), SharedMath.Fraction(SharedMath.Number("1"), SharedMath.Text("a&b")));

            string omml = WordMathMarkup.ToOmml(expression, display: true);

            Assert.Equal(expression, WordMathMarkup.FromOmml(omml));
            Assert.DoesNotContain("<m:aln", omml, StringComparison.Ordinal);
            // Word takes an ampersand in a row's own runs for a marker, so only the two markers may stand there.
            System.Xml.Linq.XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
            Assert.Equal(new[] { "&", "&" }, System.Xml.Linq.XElement.Parse(omml).Descendants(m + "eqArr")
                .SelectMany(array => array.Elements(m + "e")).SelectMany(row => row.Elements(m + "r")).Select(run => run.Value).Where(text => text.Contains("&")));
            using WordDocument document = WordDocument.Create();
            document.AddEquation(expression);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void EquationArrayWrittenByWordIsReadAndProjectedByItsColumns() {
            // Two alignment points with a column gap between them, a shorter row with quoted text, and a marker of a nested array.
            const string omml = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:eqArr>" +
                "<m:e><m:r><m:t>a&amp;=b&amp;c&amp;=d</m:t></m:r></m:e>" +
                "<m:e><m:r><m:rPr><m:nor/></m:rPr><m:t>R&amp;D</m:t></m:r><m:r><m:t>&amp;=</m:t></m:r>" +
                "<m:eqArr><m:e><m:r><m:t>x&amp;y</m:t></m:r></m:e></m:eqArr></m:e></m:eqArr></m:oMath>";

            OfficeMathExpression parsed = WordMathMarkup.FromOmml(omml);
            Assert.Equal((2, 4), (parsed.RowCount, parsed.ColumnCount));
            Assert.Equal(new[] { "a", "=b", "c", "=d", "R&D" }, parsed.Children.Take(5).Select(cell => cell.ToPlainText()));

            string docx = Path.Combine(_directoryWithFiles, "EquationArrayMarkers.docx"), doc = Path.ChangeExtension(docx, ".doc");
            using (WordDocument document = WordDocument.Create(docx)) {
                WordEquation equation = document.AddParagraph().AddEquation(omml);
                const string text = "eqarray(a=b c=d;R&D=eqarray(xy))";
                Assert.Equal(text, equation.Text);
                Assert.Equal("\\begin{aligned}a&= b&c&= d\\\\\\text{R\\&D}&= \\begin{aligned}x&y\\end{aligned}&\\text{}&\\text{}\\end{aligned}", equation.ToLatex());
                Assert.Contains("<mrow><mo>=</mo><mi>b</mi></mrow></mtd>", equation.ToMathMl(), StringComparison.Ordinal);
                Assert.Contains("columnalign=\"right left right left\"", equation.ToMathMl(), StringComparison.Ordinal);
                const string field = "\\a\\co4(a,=b,c,=d,R&D,=\\a\\co2(x,y),,)";
                Assert.Contains(field, equation.ToEquationFieldInstruction(), StringComparison.Ordinal);
                document.Save(doc);
                using WordDocument legacy = WordDocument.Load(doc);
                WordEquation saved = Assert.Single(legacy.Equations);
                Assert.Equal(text, saved.Text);
                Assert.Contains(field, saved.FieldInstruction, StringComparison.Ordinal);
            }
        }

        [Fact]
        public void EquationArrayKeepsReadingColumnsSeparatedByEmptyMarkedRuns() {
            const string mark = "<m:r><m:rPr><m:aln/></m:rPr><m:t></m:t></m:r>";
            OfficeMathExpression parsed = WordMathMarkup.FromOmml("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:eqArr>" +
                "<m:e><m:r><m:t>left</m:t></m:r>" + mark + "<m:r><m:t>right</m:t></m:r></m:e></m:eqArr></m:oMath>");
            Assert.Equal(SharedMath.EquationArray(1, 2, SharedMath.Identifier("left"), SharedMath.Identifier("right")), parsed);
        }

        [Fact]
        public void EquationArrayKeepsTheTextOfARunMarkedForAlignment() {
            const string omml = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:eqArr><m:e><m:r><m:t>a</m:t></m:r>" +
                "<m:r><m:rPr><m:aln/></m:rPr><m:t>=</m:t></m:r><m:r><m:t>b</m:t></m:r></m:e></m:eqArr></m:oMath>";

            OfficeMathExpression parsed = WordMathMarkup.FromOmml(omml);

            Assert.Equal(1, parsed.ColumnCount);
            Assert.Equal("a=b", parsed.Children[0].ToPlainText().Replace(" ", string.Empty));
        }

        [Fact]
        public void NestedEquationArrayKeepsItsOwnMarkersInsideTheOuterCell() {
            OfficeMathExpression nested = SharedMath.EquationArray(1, 2,
                SharedMath.Identifier("left"),
                SharedMath.Identifier("right"));
            OfficeMathExpression expression = SharedMath.EquationArray(1, 1, nested);

            string omml = WordMathMarkup.ToOmml(expression, display: true);
            OfficeMathExpression parsed = WordMathMarkup.FromOmml(omml);

            Assert.Equal(expression, parsed);
            using WordDocument document = WordDocument.Create();
            document.AddEquation(expression);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void SharedAdvancedMathStructuresRoundTripThroughNativeOmml() {
            OfficeMathExpression[] expressions = {
                SharedMath.LeftSubSuperscript(SharedMath.Identifier("T"), SharedMath.Identifier("i"), SharedMath.Identifier("j")),
                SharedMath.LowerLimit(SharedMath.Identifier("lim"), SharedMath.Identifier("x")),
                SharedMath.UpperLimit(SharedMath.Identifier("max"), SharedMath.Identifier("n")),
                SharedMath.Nary("∑", SharedMath.Identifier("x"), upper: SharedMath.Identifier("n")),
                SharedMath.SlashedFraction(SharedMath.Identifier("a"), SharedMath.Identifier("b")),
                SharedMath.DelimiterList("[", "]", ";", SharedMath.Identifier("a"), SharedMath.Identifier("b"))
            };

            Assert.All(expressions, expression => {
                string omml = WordMathMarkup.ToOmml(expression, display: true);
                Assert.Equal(expression, WordMathMarkup.FromOmml(omml));
                using WordDocument document = WordDocument.Create();
                document.AddEquation(expression);
                Assert.Empty(document.ValidateDocument());
            });
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void SharedStackNodesRoundTripThroughEquationArrays(bool stretch) {
            OfficeMathExpression expression = stretch
                ? SharedMath.StretchStack(SharedMath.Identifier("a"), SharedMath.Identifier("b"))
                : SharedMath.Stack(SharedMath.Identifier("a"), SharedMath.Identifier("b"));

            string omml = WordMathMarkup.ToOmml(expression);

            Assert.Contains("<m:eqArr", omml, StringComparison.Ordinal);
            Assert.Equal(expression, WordMathMarkup.FromOmml(omml));
        }

        [Fact]
        public void TexStructuresBecomeTheirOfficeMathCounterparts() {
            OfficeMathExpression expression = OfficeMathMarkup.FromLatex(
                @"\binom{n}{k}+\underbrace{a+b}_{n}+\textcolor{red}{x}+\left[\begin{matrix}1&0\\0&1\end{matrix}\right]+\int_0^1 f+\color{red}{\xcancel{x}}+\vphantom{x}+\smash[b]{y}");
            using WordDocument document = WordDocument.Create();
            document.AddEquation(expression);
            string omml = WordMathMarkup.ToOmml(expression);

            Assert.Contains("<m:type m:val=\"noBar\"", omml, StringComparison.Ordinal);
            Assert.Contains("<m:groupChr>", omml, StringComparison.Ordinal);
            Assert.Contains("w:val=\"FF0000\"", omml, StringComparison.Ordinal);
            Assert.Contains("<m:m>", omml, StringComparison.Ordinal);
            Assert.Contains("<m:limLoc m:val=\"subSup\"", omml, StringComparison.Ordinal);
            Assert.Empty(document.ValidateDocument());
        }

        [Theory]
        [InlineData(@"\int_0^1 f", "subSup")]
        [InlineData(@"\int\limits_0^1 f", "undOvr")]
        [InlineData(@"\sum\nolimits_0^1 f", "subSup")]
        [InlineData(@"\sum_0^1 f", null)]
        public void LimitsKeepTheirPlaceInOfficeMath(string latex, string? location) {
            OfficeMathExpression expression = OfficeMathMarkup.FromLatex(latex);
            string omml = WordMathMarkup.ToOmml(expression);

            if (location == null) Assert.DoesNotContain("limLoc", omml, StringComparison.Ordinal);
            else Assert.Contains("<m:limLoc m:val=\"" + location + "\"", omml, StringComparison.Ordinal);
            Assert.Equal(expression, WordMathMarkup.FromOmml(omml));
            // Word sets the limits of an integral beside the sign when nothing is said.
            OfficeMathExpression unstated = WordMathMarkup.FromOmml(System.Text.RegularExpressions.Regex.Replace(omml, "<m:limLoc[^>]*>", string.Empty));
            Assert.Equal(OfficeMathMarkup.FromLatex(latex.Replace("\\limits", string.Empty).Replace("\\nolimits", string.Empty)), unstated);
        }

        // The LaTeX and MathML of an equation say what Word shows, whoever wrote the equation.
        [Theory]
        [InlineData("<m:func><m:fName><m:r><m:t>sin</m:t></m:r></m:fName><m:e><m:d><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:e></m:func>",
            "\\sin\\left(x\\right)", "<mi>sin</mi><mo>\u2061</mo><mrow><mo fence=\"true\" stretchy=\"true\" form=\"prefix\">(</mo><mi>x</mi>", "sin(x)", " EQ sin\\b\\lc\\(\\rc\\)(x) ")]
        [InlineData("<m:func><m:fName><m:limLow><m:e><m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>lim</m:t></m:r></m:e><m:lim><m:r><m:t>n</m:t></m:r></m:lim></m:limLow></m:fName><m:e><m:r><m:t>x</m:t></m:r></m:e></m:func>",
            "\\underset{n}{\\mathrm{lim}} \\, x", "<munder><mi mathvariant=\"normal\">lim</mi><mi>n</mi></munder>", "lim_(n)(x)", null)]
        [InlineData("<m:nary><m:naryPr><m:limLoc m:val=\"undOvr\"/><m:supHide m:val=\"1\"/></m:naryPr><m:sub><m:r><m:t>D</m:t></m:r></m:sub><m:sup><m:r><m:t>q</m:t></m:r></m:sup><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary>",
            "\\int\\limits_{D} {x}", "<munder><mo>∫</mo><mi>D</mi></munder>", "int_(D)(x)", null)]
        [InlineData("<m:nary><m:naryPr><m:chr m:val=\"\"/></m:naryPr><m:sub/><m:sup/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary>", "x", "<mi>x</mi>", "(x)", null)]
        [InlineData("<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val=\"2\"/><m:mcJc m:val=\"right\"/></m:mcPr></m:mc></m:mcs></m:mPr><m:mr><m:e><m:r><m:t>1</m:t></m:r></m:e><m:e><m:r><m:t>2</m:t></m:r></m:e></m:mr></m:m>",
            "\\begin{array}{rr}1&2\\end{array}", "columnalign=\"right right\"", "matrix(1,2)", null)]
        [InlineData("<m:f><m:num><m:r><m:t>2x+</m:t></m:r><m:r><m:t>y₀</m:t></m:r></m:num><m:den><m:r><m:t>𝑛</m:t></m:r></m:den></m:f>",
            "\\frac{2 x + y ₀}{\\mathit{\\text{𝑛}}}", "<mfrac><mrow><mn>2</mn><mi>x</mi><mo>+</mo><mi>y</mi>", "(2x+y₀)/(𝑛)", null)]
        [InlineData("<m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/></m:dPr><m:e><m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/></m:dPr><m:e><m:m><m:mr><m:e><m:r><m:t>1</m:t></m:r></m:e></m:mr></m:m></m:e></m:d></m:e></m:d>",
            "\\left[\\begin{bmatrix}1\\end{bmatrix}\\right]", "<mn>1</mn>", "[[matrix(1)]]", null)]
        // The sign after a letter or a closing bracket is a prime, also in a run of its own; in text it is an apostrophe.
        [InlineData("<m:r><m:t>x'=f</m:t></m:r><m:d><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d><m:r><m:t>''</m:t></m:r><m:r><m:rPr><m:nor/></m:rPr><m:t>it's</m:t></m:r>",
            "x' = f \\left(x\\right)'' \\text{it's}", "<msup><mi>x</mi><mo>\u2032</mo></msup>", "x'=f(x)''it's", null)]
        // The colors of runs and of the signs a structure draws, whoever wrote them.
        [InlineData("<m:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><m:t>a+</m:t></m:r><m:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><m:t>b</m:t></m:r><m:r><w:rPr><w:color w:val=\"auto\"/></w:rPr><m:t>c</m:t></m:r><m:rad><m:radPr><m:degHide m:val=\"1\"/><m:ctrlPr><w:rPr><w:color w:val=\"0000FF\"/></w:rPr></m:ctrlPr></m:radPr><m:deg/><m:e><m:r><w:rPr><w:color w:val=\"0000FF\"/></w:rPr><m:t>d</m:t></m:r></m:e></m:rad>",
            "\\textcolor[HTML]{FF0000}{a + b} c \\textcolor[HTML]{0000FF}{\\sqrt{d}}", "<mrow mathcolor=\"#FF0000\"><mi>a</mi><mo>+</mo><mi>b</mi></mrow><mi>c</mi><msqrt mathcolor=\"#0000FF\">", "a+bcsqrt(d)", null)]
        // A frame that is crossed out has one color, and hidden edges leave only the lines.
        [InlineData("<m:borderBox><m:borderBoxPr><m:strikeBLTR/><m:ctrlPr><w:rPr><w:color w:val=\"0000FF\"/></w:rPr></m:ctrlPr></m:borderBoxPr><m:e><m:r><w:rPr><w:color w:val=\"0000FF\"/></w:rPr><m:t>x</m:t></m:r></m:e></m:borderBox>",
            "\\textcolor[HTML]{0000FF}{\\cancel{\\boxed{x}}}", "<menclose notation=\"updiagonalstrike\" mathcolor=\"#0000FF\"", "x", null)]
        [InlineData("<m:borderBox><m:borderBoxPr><m:hideTop/><m:hideBot/><m:hideLeft/><m:hideRight/><m:strikeTLBR/></m:borderBoxPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:borderBox>",
            "\\bcancel{x}", "<menclose notation=\"downdiagonalstrike\"", "x", null)]
        [InlineData("<m:phant><m:phantPr><m:show m:val=\"0\"/><m:zeroWid/><m:zeroDesc/></m:phantPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:phant><m:phant><m:phantPr><m:zeroAsc/></m:phantPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:phant>",
            "\\smash[b]{\\vphantom{x}} \\smash[t]{y}", "<mpadded depth=\"0\"><mpadded width=\"0\"><mphantom><mi>x</mi></mphantom></mpadded></mpadded><mpadded height=\"0\"><mi>y</mi></mpadded>", "y", " EQ y ")]
        // The marker of an equation array divides a run that names the kind of its text, too.
        [InlineData("<m:eqArr><m:e><m:r xmlns:oim=\"https://schemas.evotec.xyz/officeimo/math\" oim:kind=\"Identifier\"><m:t>a&amp;b</m:t></m:r></m:e></m:eqArr>",
            "\\begin{aligned}a&b\\end{aligned}", "<mi>a</mi>", "eqarray(ab)", null)]
        // A sign keeps its spacing at the edge of a color, and the runs a document splits its text into change nothing.
        [InlineData("<m:r><m:t>a</m:t></m:r><m:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><m:t>+b</m:t></m:r>",
            "a \\textcolor[HTML]{FF0000}{+} \\textcolor[HTML]{FF0000}{b}", "<mi>a</mi><mo mathcolor=\"#FF0000\">+</mo><mi mathcolor=\"#FF0000\">b</mi>", "a+b", null)]
        [InlineData("<m:r><m:t>x'</m:t></m:r><m:r><m:t>'</m:t></m:r><m:r><m:t>=1</m:t></m:r><m:r><m:t>.</m:t></m:r><m:r><m:t>5+</m:t></m:r><m:r><m:t>.5y'</m:t></m:r><m:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><m:t>'</m:t></m:r><m:r><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><m:t>'</m:t></m:r>",
            "x'' = 1.5 + .5 y^{\\prime \\textcolor[HTML]{FF0000}{″}}", "<msup><mi>x</mi><mo>\u2033</mo></msup><mo>=</mo><mn>1.5</mn>", "x''=1.5+.5y'''", null)]
        public void EquationIsExportedAsWordShowsIt(string omml, string latex, string mathMl, string text, string? field) {
            using WordDocument document = WordDocument.Create();
            WordEquation equation = document.AddParagraph().AddEquation("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" + omml + "</m:oMath>");

            Assert.Equal(latex, equation.ToLatex());
            Assert.Contains(mathMl, equation.ToMathMl(), StringComparison.Ordinal);
            Assert.Equal(text, equation.Text);
            if (field != null) Assert.Contains(field, equation.ToEquationFieldInstruction(), StringComparison.Ordinal);
        }

        [Fact]
        public void MathMlStopsAtItsCharacterLimit() {
            using WordDocument document = WordDocument.Create();
            WordEquation equation = document.AddParagraph().AddEquation(OfficeMathMarkup.FromLatex(string.Join("+", Enumerable.Repeat(@"\frac{a}{b}", 5000))));
            int length = equation.ToMathMl().Length;

            Assert.Equal(length, equation.ToMathMl(length, 100).Length);
            // The elements alone go over a small limit before any is made; text that XML escapes is known only once written.
            foreach (int limit in new[] { 1000, length - 1 }) {
                var failure = Assert.Throws<OfficeIMO.OpenXml.Internal.OfficeMathOutputLimitExceededException>(() => equation.ToMathMl(limit, 100));
                Assert.InRange(failure.Actual, limit + 1, limit + 100);
            }
        }

        [Fact]
        public void SharedMathReplacementPreservesDisplayMathParagraphProperties() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMathParaPr><m:jc m:val=\"center\"/></m:oMathParaPr><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddEquation(omml).Paragraph;
            OpenXmlElement mathParagraph = Assert.Single(paragraph.Xml().Descendants(),
                element => element.LocalName == "oMathPara");
            OpenXmlElement properties = Assert.Single(mathParagraph.ChildElements,
                element => element.LocalName == "oMathParaPr");
            string originalProperties = properties.OuterXml;

            Assert.Single(document.Equations).Expression(SharedMath.Fraction(
                SharedMath.Identifier("a"), SharedMath.Identifier("b")));

            mathParagraph = Assert.Single(paragraph.Xml().Descendants(),
                element => element.LocalName == "oMathPara");
            Assert.Equal(originalProperties, Assert.Single(mathParagraph.ChildElements,
                element => element.LocalName == "oMathParaPr").OuterXml);
            Assert.Single(mathParagraph.ChildElements, element => element.LocalName == "oMath");
            Assert.Contains("<m:f>", mathParagraph.OuterXml, StringComparison.Ordinal);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void TextSetterReplacesComplexMathStructureWithSimpleMathText() {
            var filePath = Path.Combine(_directoryWithFiles, "UpdatedComplexEquationText.docx");
            using (var document = WordDocument.Create(filePath)) {
                const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara>";
                WordParagraph equation = document.AddParagraph().AddEquation(omml).Paragraph;

                equation.Text = "total";
                document.Save();
            }

            using WordprocessingDocument package = WordprocessingDocument.Open(filePath, false);
            M.OfficeMath math = Assert.Single(package.MainDocumentPart!.Document.Body!.Descendants<M.OfficeMath>());
            M.Text text = Assert.Single(math.Descendants<M.Text>());
            Assert.Equal("total", text.Text);
            Assert.Empty(math.Descendants<M.Superscript>());
        }

        [Fact]
        public void EquationText_PreservesExplicitlyEmptyOneSidedDelimiters() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:d><m:dPr><m:begChr m:val=\"{\"/><m:endChr m:val=\"\"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>" +
                "<m:r><m:t>+</m:t></m:r>" +
                "<m:d><m:dPr><m:begChr m:val=\"\"/><m:endChr m:val=\"}\"/></m:dPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:d>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();

            WordParagraph equationParagraph = document.AddParagraph().AddEquation(omml).Paragraph;

            Assert.Equal("{x+y}", equationParagraph.Text);
            Assert.Equal("{x+y}", Assert.Single(document.Equations).Text);
            Assert.Single(document.Find("{x+y}").Paragraphs);
            Assert.Equal(1, document.ReplaceAll("{x+y}", "z"));
            Assert.Equal("z", equationParagraph.Text);
            Assert.Equal("z", Assert.Single(document.Equations).Text);
        }

        [Fact]
        public void EquationText_UsesDefaultParenthesesOnlyWhenDelimiterPropertiesAreMissing() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:d><m:dPr/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();

            WordParagraph equationParagraph = document.AddParagraph().AddEquation(omml).Paragraph;

            Assert.Equal("(x)", equationParagraph.Text);
        }

        [Fact]
        public void EquationText_DoesNotBorrowDelimiterCharactersFromNestedExpressions() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:d><m:dPr/><m:e><m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/></m:dPr>" +
                "<m:e><m:r><m:t>x</m:t></m:r></m:e></m:d></m:e></m:d>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();

            WordParagraph equationParagraph = document.AddParagraph().AddEquation(omml).Paragraph;

            Assert.Equal("([x])", equationParagraph.Text);
        }

        [Fact]
        public void Equation_ProjectsOmmlToLatexMathMlAndLegacyEqField() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);

            WordEquation equation = Assert.Single(document.Equations);

            Assert.Equal(WordEquationRepresentation.Omml, equation.Representation);
            Assert.Equal("(a)/(b)", equation.Text);
            Assert.Equal("\\frac{a}{b}", equation.ToLatex());
            Assert.Contains("<mfrac>", equation.ToMathMl(), StringComparison.Ordinal);
            Assert.Contains("\\f(a,b)", equation.ToEquationFieldInstruction(), StringComparison.Ordinal);
        }

        [Fact]
        public void Equation_ProjectsEveryOmmlFractionTypeAcrossRepresentations() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>" +
                "<m:f><m:fPr><m:type m:val=\"lin\"/></m:fPr><m:num><m:r><m:t>c</m:t></m:r></m:num><m:den><m:r><m:t>d</m:t></m:r></m:den></m:f>" +
                "<m:f><m:fPr><m:type m:val=\"noBar\"/></m:fPr><m:num><m:r><m:t>e</m:t></m:r></m:num><m:den><m:r><m:t>f</m:t></m:r></m:den></m:f>" +
                "<m:f><m:fPr><m:type m:val=\"skw\"/></m:fPr><m:num><m:r><m:t>g</m:t></m:r></m:num><m:den><m:r><m:t>h</m:t></m:r></m:den></m:f>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);

            WordEquation equation = Assert.Single(document.Equations);

            Assert.Equal("(a)/(b)c/dstack(e,f)g⁄h", equation.Text);
            string latex = equation.ToLatex();
            Assert.Contains("\\frac{a}{b}", latex, StringComparison.Ordinal);
            Assert.Contains("c / d", latex, StringComparison.Ordinal);
            Assert.Contains("\\genfrac{}{}{0pt}{}{e}{f}", latex, StringComparison.Ordinal);
            Assert.Contains("\\left.g\\middle/h\\right.", latex, StringComparison.Ordinal);

            string mathMl = equation.ToMathMl();
            Assert.Contains("<mfrac><mi>a</mi><mi>b</mi></mfrac>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<mi>c</mi><mo>/</mo><mi>d</mi>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<mfrac linethickness=\"0\"><mi>e</mi><mi>f</mi></mfrac>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<mfrac bevelled=\"true\"><mi>g</mi><mi>h</mi></mfrac>", mathMl, StringComparison.Ordinal);

            string field = equation.ToEquationFieldInstruction();
            Assert.Contains("\\f(a,b)", field, StringComparison.Ordinal);
            Assert.Contains("c/d", field, StringComparison.Ordinal);
            Assert.Contains("\\a\\co1(e,f)", field, StringComparison.Ordinal);
            Assert.Contains("g⁄h", field, StringComparison.Ordinal);
        }

        [Fact]
        public void Equation_ProjectsCommonOmmlStructuresToNativeEqSwitches() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:rad><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>" +
                "<m:sSup><m:e><m:r><m:t>y</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>" +
                "<m:bar><m:barPr><m:pos m:val=\"top\"/></m:barPr><m:e><m:r><m:t>z</m:t></m:r></m:e></m:bar>" +
                "<m:m><m:mr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:mr></m:m>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);

            string field = Assert.Single(document.Equations).ToEquationFieldInstruction();

            Assert.Contains("\\r(,x)", field, StringComparison.Ordinal);
            Assert.Contains("y\\s\\up8(2)", field, StringComparison.Ordinal);
            Assert.Contains("\\x\\to(z)", field, StringComparison.Ordinal);
            Assert.Contains("\\a\\co2(a,b)", field, StringComparison.Ordinal);
        }

        [Fact]
        public void Equation_ProjectionsEscapeClosingEqParenthesesAndHonorBottomBars() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:f><m:num><m:r><m:t>a)</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>" +
                "<m:bar><m:barPr><m:pos m:val=\"bot\"/></m:barPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:bar>" +
                "<m:groupChr><m:groupChrPr><m:chr m:val=\"⏟\"/></m:groupChrPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:groupChr>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);

            WordEquation equation = Assert.Single(document.Equations);

            Assert.Contains("\\f(a\\),b)", equation.ToEquationFieldInstruction(), StringComparison.Ordinal);
            Assert.Contains("\\underline{x}", equation.ToLatex(), StringComparison.Ordinal);
            string mathMl = equation.ToMathMl();
            Assert.Contains("<munder accentunder=\"true\"><mi>x</mi><mo>_</mo></munder>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<munder accentunder=\"true\"><mi>y</mi><mo>⏟</mo></munder>", mathMl, StringComparison.Ordinal);
        }

        [Fact]
        public void Equation_ProjectionsApplyOmmlCharacterDefaultsAndDelimiterSeparators() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:acc><m:e><m:r><m:t>x</m:t></m:r></m:e></m:acc>" +
                "<m:groupChr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:groupChr>" +
                "<m:nary><m:sub><m:r><m:t>i</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>z</m:t></m:r></m:e></m:nary>" +
                "<m:d><m:dPr><m:sepChr m:val=\"|\"/></m:dPr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d>" +
                "<m:d><m:dPr/><m:e><m:r><m:t>c</m:t></m:r></m:e><m:e><m:r><m:t>d</m:t></m:r></m:e></m:d>" +
                "<m:d><m:dPr><m:sepChr m:val=\"\"/></m:dPr><m:e><m:r><m:t>e</m:t></m:r></m:e><m:e><m:r><m:t>f</m:t></m:r></m:e></m:d>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);

            WordEquation equation = Assert.Single(document.Equations);

            Assert.Equal("hat(x)underbrace(y)int_(i)^(n)(z)(a|b)(c│d)(ef)", equation.Text);
            string latex = equation.ToLatex();
            Assert.Contains("\\widehat{x}", latex, StringComparison.Ordinal);
            Assert.Contains("\\underbrace{y}", latex, StringComparison.Ordinal);
            Assert.Contains("\\int_{i}^{n} {z}", latex, StringComparison.Ordinal);
            Assert.Contains("\\left(a\\middle|b\\right)", latex, StringComparison.Ordinal);
            Assert.Contains("\\left(c\\middle|d\\right)", latex, StringComparison.Ordinal);
            Assert.Contains("\\left(e\\mathpunct{}f\\right)", latex, StringComparison.Ordinal);

            string mathMl = equation.ToMathMl();
            Assert.Contains("<mover accent=\"true\"><mi>x</mi><mo>^</mo></mover>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<munder accentunder=\"true\"><mi>y</mi><mo>⏟</mo></munder>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<mo>∫</mo>", mathMl, StringComparison.Ordinal);
            Assert.Contains("<mo separator=\"true\">|</mo>", mathMl, StringComparison.Ordinal);

            string field = equation.ToEquationFieldInstruction();
            Assert.Contains("\\o(x,̂)", field, StringComparison.Ordinal);
            Assert.Contains("\\i(i,n,z)", field, StringComparison.Ordinal);
            Assert.Contains("(a|b)", field, StringComparison.Ordinal);
            Assert.Contains("(c│d)", field, StringComparison.Ordinal);
            Assert.Contains("(ef)", field, StringComparison.Ordinal);
            Assert.Equal("∫", equation.ToExpression().Children[2].Character);
            string doc = Path.Combine(_directoryWithFiles, "EquationCharacterDefaults.doc");
            document.Save(doc);
            using WordDocument legacy = WordDocument.Load(doc);
            Assert.Contains("\\i(i,n,z)", Assert.Single(legacy.Equations).FieldInstruction, StringComparison.Ordinal);
        }

        [Fact]
        public void Equation_EscapesFunctionParenthesesInsideEqArguments() {
            const string omml = "<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath>" +
                "<m:f><m:num><m:func><m:fName><m:r><m:t>sin</m:t></m:r></m:fName><m:e><m:r><m:t>x</m:t></m:r></m:e></m:func></m:num>" +
                "<m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>" +
                "</m:oMath></m:oMathPara>";
            using WordDocument document = WordDocument.Create();
            document.AddEquation(omml);

            string instruction = Assert.Single(document.Equations).ToEquationFieldInstruction();

            Assert.Contains("\\f(sin\\(x\\),b)", instruction, StringComparison.Ordinal);
        }

        [Fact]
        public void EquationOccurrences_DiscoverMathInsideVisibleRevisionWrappers() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("before ");
            var insertedRun = new InsertedRun(new M.OfficeMath(new M.Run(new M.Text("inserted")))) {
                Id = "1",
                Author = "Reviewer"
            };
            var moveToRun = new MoveToRun(new M.OfficeMath(new M.Run(new M.Text("moved")))) {
                Id = "2",
                Author = "Reviewer"
            };
            paragraph.Edit(p => p.Append(insertedRun, moveToRun));
            paragraph.AddText(" after");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            List<OpenXmlElement> paragraphChildren = paragraph.Xml().ChildElements.ToList();

            Assert.Equal(new[] { "inserted", "moved" }, occurrences.Select(occurrence => occurrence.Equation.Text));
            Assert.Equal(
                new[] { paragraphChildren.FindIndex(child => child is InsertedRun), paragraphChildren.FindIndex(child => child is MoveToRun) },
                occurrences.Select(occurrence => occurrence.StartChildIndex));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void EquationOccurrences_DiscoverOmmlAndEqFieldsInsideInlineContentControls() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("before ");
            var content = new SdtContentRun(
                new M.OfficeMath(new M.Run(new M.Text("omml"))),
                new SimpleField(new Run(new Text("simple"))) { Instruction = " EQ x " },
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" EQ \\f(a,b) ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("complex")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            var contentControl = new SdtRun(
                new SdtProperties(new SdtId { Val = 2076 }),
                content);
            paragraph.Edit(p => p.Append(contentControl));
            paragraph.AddText(" after");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            int contentControlIndex = paragraph.Xml().ChildElements.ToList().FindIndex(child => child is SdtRun);

            Assert.Equal(new[] { "omml", "simple", "complex" }, occurrences.Select(occurrence => occurrence.Equation.Text));
            Assert.All(occurrences, occurrence => Assert.Equal(contentControlIndex, occurrence.StartChildIndex));
            Assert.Equal(new[] { "omml", "simple", "complex" }, document.Equations.Select(equation => equation.Text));
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void EquationOccurrences_DiscoverAndOrderMathInsideHyperlinks() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("before ");
            var hyperlink = new Hyperlink(
                new Run(new Text("link-prefix ")),
                new M.OfficeMath(new M.Run(new M.Text("linked"))),
                new Run(new Text(" link-suffix"))) {
                Anchor = "equation-target"
            };
            paragraph.Edit(p => p.Append(hyperlink));
            paragraph.AddText(" after");
            OfficeXmlNode hyperlinkNode = paragraph.ParagraphNode.Child(WordXml.W, "hyperlink");
            OfficeXmlNode.ChildList hyperlinkRuns = hyperlinkNode.Children(WordXml.W, "r");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            WordEquationOccurrence occurrence = Assert.Single(occurrences);
            IReadOnlyList<WordEquationContentSegment> segments =
                WordEquation.GetVisibleContentSegments(hyperlinkNode, occurrences);

            Assert.Equal("linked", occurrence.Equation.Text);
            Assert.Collection(
                segments,
                segment => {
                    Assert.Equal("link-prefix ", segment.Text);
                    Assert.Equal(hyperlinkRuns.First(), segment.SourceElement);
                },
                segment => Assert.Same(occurrence.Equation, segment.Equation),
                segment => {
                    Assert.Equal(" link-suffix", segment.Text);
                    Assert.Equal(hyperlinkRuns.Last(), segment.SourceElement);
                });
            Assert.Equal("link-prefix linked link-suffix", WordEquation.GetVisibleTextWithEquations(hyperlinkNode, occurrences));
            WordParagraph equationParagraph = Assert.Single(document.ParagraphsEquations);
            Assert.True(equationParagraph.IsHyperlink);
            Assert.Equal("linked", equationParagraph.Equation!.Text);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void EquationContentSegments_PreserveHyperlinkContextAndOrderedRunArtifacts() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            var breakRun = new Run(new Text("before-break"), new Break(), new Text("after-break"));
            var hyperlink = new Hyperlink(
                new Run(new Text("prefix")),
                new M.OfficeMath(new M.Run(new M.Text("linked"))),
                breakRun,
                new Run(new Text("suffix"))) {
                Anchor = "equation-target"
            };
            paragraph.Edit(p => p.Append(hyperlink));
            OfficeXmlNode hyperlinkNode = paragraph.ParagraphNode.Child(WordXml.W, "hyperlink");
            OfficeXmlNode breakRunNode = hyperlinkNode.Child(WordXml.W, "r").NextSiblingNamed(WordXml.W, "r");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            IReadOnlyList<WordEquationContentSegment> segments = WordEquation.GetVisibleContentSegments(hyperlinkNode, occurrences);

            Assert.Collection(
                segments,
                segment => Assert.Equal("prefix", segment.Text),
                segment => {
                    Assert.Equal("linked", segment.Equation?.Text);
                    Assert.Equal(hyperlinkNode, segment.SourceElement);
                    Assert.True(segment.CreateSourceParagraph(document, paragraph.ParagraphNode, paragraph).IsHyperlink);
                },
                segment => Assert.Equal("before-break", segment.Text),
                segment => {
                    Assert.True(segment.IsRunArtifact);
                    Assert.Equal(breakRunNode, segment.SourceElement);
                    Assert.True(segment.ArtifactElement.Is(WordXml.W, "br"));
                },
                segment => Assert.Equal("after-break", segment.Text),
                segment => Assert.Equal("suffix", segment.Text));
            Assert.Equal("prefixlinkedbefore-break\nafter-breaksuffix", WordEquation.GetVisibleTextWithEquations(hyperlinkNode, occurrences));
        }

        [Fact]
        public void EquationContentSegments_PreserveHyperlinkContextThroughInlineContentControl() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            var contentControl = new SdtRun(
                new SdtProperties(new SdtId { Val = 2078 }),
                new SdtContentRun(
                    new Run(new Text("prefix")),
                    new M.OfficeMath(new M.Run(new M.Text("nested-linked"))),
                    new Run(new Text("suffix"))));
            var hyperlink = new Hyperlink(contentControl) { Anchor = "nested-equation-target" };
            paragraph.Edit(p => p.Append(hyperlink));
            OfficeXmlNode hyperlinkNode = paragraph.ParagraphNode.Child(WordXml.W, "hyperlink");
            OfficeXmlNode contentControlNode = hyperlinkNode.Child(WordXml.W, "sdt");

            WordEquationOccurrence occurrence = Assert.Single(WordEquation.GetOccurrences(document, paragraph.ParagraphNode));
            WordEquationContentSegment equationSegment = Assert.Single(
                WordEquation.GetVisibleContentSegments(hyperlinkNode, new[] { occurrence }),
                segment => segment.Equation != null);

            Assert.Equal(contentControlNode, equationSegment.SourceElement);
            WordParagraph source = equationSegment.CreateSourceParagraph(document, paragraph.ParagraphNode, paragraph);
            Assert.True(source.IsStructuredDocumentTag);
            Assert.True(source.IsHyperlink);
            Assert.Equal("nested-equation-target", source.Hyperlink?.Anchor);
        }

        [Fact]
        public void EquationContentSegments_FormControlVisibleTextDoesNotDuplicateNestedEquation() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            var contentControl = new SdtRun(
                new SdtProperties(
                    new W14.SdtContentCheckBox(new W14.Checked { Val = W14.OnOffValues.One })),
                new SdtContentRun(
                    new M.OfficeMath(new M.Run(new M.Text("approved"))),
                    new Run(new Text("☑")),
                    new Run(new Text(" confirmed"))));
            paragraph.Edit(p => p.Append(contentControl));
            OfficeXmlNode contentControlNode = paragraph.ParagraphNode.Child(WordXml.W, "sdt");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            IReadOnlyList<WordEquationContentSegment> segments = WordEquation.GetVisibleContentSegments(contentControlNode, occurrences);

            Assert.Collection(
                segments,
                segment => Assert.Equal("approved", segment.Equation?.Text),
                segment => {
                    Assert.True(segment.IsRunArtifact);
                    Assert.Equal("☑ confirmed", segment.ArtifactVisibleText);
                });
            Assert.Equal("approved☑ confirmed", WordEquation.GetVisibleTextWithEquations(contentControlNode, occurrences));
        }

        [Fact]
        public void EquationContentSegments_FormControlDoesNotLeakDeletedOrMovedFromText() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            var contentControl = new SdtRun(
                new SdtProperties(
                    new W14.SdtContentCheckBox(new W14.Checked { Val = W14.OnOffValues.One })),
                new SdtContentRun(
                    new DeletedRun(new Run(new Text("deleted-secret"))),
                    new MoveFromRun(new Run(new Text("moved-secret"))),
                    new M.OfficeMath(new M.Run(new M.Text("approved"))),
                    new Run(new Text(" visible"))));
            paragraph.Edit(p => p.Append(contentControl));
            OfficeXmlNode contentControlNode = paragraph.ParagraphNode.Child(WordXml.W, "sdt");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            IReadOnlyList<WordEquationContentSegment> segments = WordEquation.GetVisibleContentSegments(contentControlNode, occurrences);

            Assert.Equal("approved visible", WordEquation.GetVisibleTextWithEquations(contentControlNode, occurrences));
            Assert.DoesNotContain(segments, segment => segment.ArtifactVisibleText?.Contains("secret", StringComparison.Ordinal) == true);
        }

        [Fact]
        public void EquationContentSegments_PictureControlEmitsDrawingArtifactBesideEquation() {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph();
            var drawing = new DocumentFormat.OpenXml.Wordprocessing.Drawing();
            var contentControl = new SdtRun(
                new SdtProperties(new SdtContentPicture()),
                new SdtContentRun(
                    new Run(drawing),
                    new M.OfficeMath(new M.Run(new M.Text("pictured")))));
            paragraph.Edit(p => p.Append(contentControl));
            OfficeXmlNode contentControlNode = paragraph.ParagraphNode.Child(WordXml.W, "sdt");
            OfficeXmlNode drawingNode = contentControlNode.Child(WordXml.W, "sdtContent").Child(WordXml.W, "r").Child(WordXml.W, "drawing");

            IReadOnlyList<WordEquationOccurrence> occurrences = WordEquation.GetOccurrences(document, paragraph.ParagraphNode);
            IReadOnlyList<WordEquationContentSegment> segments = WordEquation.GetVisibleContentSegments(contentControlNode, occurrences);

            Assert.Collection(
                segments,
                segment => {
                    Assert.True(segment.IsRunArtifact);
                    Assert.Equal(drawingNode, segment.ArtifactElement);
                },
                segment => Assert.Equal("pictured", segment.Equation?.Text));
        }

        [Fact]
        public void WordFieldType_ExistingNumericValuesRemainStableWhenEqIsAdded() {
            Assert.Equal(19, (int)WordFieldType.FileName);
            Assert.Equal(71, (int)WordFieldType.Formula);
            Assert.Equal(72, (int)WordFieldType.EQ);
        }
    }
}
