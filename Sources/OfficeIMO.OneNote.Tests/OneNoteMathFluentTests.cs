using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote.Tests;

public sealed class OneNoteMathFluentTests {
    [Fact]
    public void ExpressionMethodsRefreshTheProjectionsLikeTheModel() {
        OfficeMathExpression expression = OfficeMath.Fraction(OfficeMath.Identifier("x"), OfficeMath.Number("2"));

        OneNoteMath math = new OneNoteMath().Expression(expression);
        OneNoteMath expected = new OneNoteMath().SetExpression(expression);
        Assert.Same(expression, math.Expression);
        Assert.Equal(expected.Text, math.Text);
        Assert.Equal(expected.MathMl, math.MathMl);
        Assert.Equal(expected.Latex, math.Latex);
        Assert.False(string.IsNullOrEmpty(math.Latex));

        OneNoteTextRun run = new OneNoteTextRun().MathExpression(expression);
        OneNoteTextRun expectedRun = new OneNoteTextRun().SetMathExpression(expression);
        Assert.Equal(expectedRun.Text, run.Text);
        Assert.True(run.Style.IsMath.GetValueOrDefault());
        Assert.Same(expression, run.MathExpression);
    }
}
