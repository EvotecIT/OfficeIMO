using System.Collections;
using System.Reflection;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfContentStreamBuilderResetTests {
    // Table cells reuse one builder; a reset builder must be indistinguishable from a new one, including any field
    // added to the builder or its text state later.
    [Fact]
    public void ResetBuilderMatchesANewBuilder() {
        var used = new ContentStreamBuilder(new StringBuilder());
        used.SaveState().SaveState()
            .FillColor(new global::OfficeIMO.OfficeColor(10, 20, 30))
            .BeginText().TextLeading(14).TextMatrix(12, 700).WordSpacing(2).CharacterSpacing(1).HorizontalTextScaling(90)
            .Font("F1", 10, syntheticOblique: true, syntheticBold: true).TextRise(3);
        used.Reset(new StringBuilder());

        var fresh = new ContentStreamBuilder(new StringBuilder());
        _ = Property(fresh, "T");

        AssertSameState(fresh, used, "ContentStreamBuilder");
        AssertSameState(Property(fresh, "T")!, Property(used, "T")!, "TextState");
    }

    private static object? Property(object target, string name) =>
        target.GetType().GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(target);

    private static void AssertSameState(object expected, object actual, string owner) {
        foreach (FieldInfo field in expected.GetType().GetFields(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)) {
            if (field.Name is "_sb" or "_text" or "_codeBuffer") continue;
            object? left = field.GetValue(expected);
            object? right = field.GetValue(actual);
            if (left is ICollection || right is ICollection) {
                Assert.True(((left as ICollection)?.Count ?? 0) == ((right as ICollection)?.Count ?? 0), owner + "." + field.Name);
                continue;
            }
            Assert.True(Equals(left, right), owner + "." + field.Name + ": expected " + left + ", reset " + right);
        }
    }
}
