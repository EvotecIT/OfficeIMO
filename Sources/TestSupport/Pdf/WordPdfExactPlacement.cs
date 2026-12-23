using System;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Tests;

/// <summary>Layout tests check exact positions; the tests of Word's device rounding turn it back on for their own export.</summary>
internal static class WordPdfExactPlacement {
#pragma warning disable CA2255 // Test assembly startup only.
    [ModuleInitializer]
    internal static void Use() => AppContext.SetSwitch("OfficeIMO.Word.Pdf.UseExactPlacement", true);
#pragma warning restore CA2255
}
