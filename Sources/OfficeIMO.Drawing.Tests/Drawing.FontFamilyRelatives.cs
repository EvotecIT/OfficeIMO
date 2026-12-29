using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>A relative such as Aptos Display shares the typographic family, weight and width of the regular face.</summary>
public sealed class FontFamilyRelativesTests {
    [Theory]
    [InlineData("harboursans.ttf", "harboursansdisplay.ttf", "harboursansl.ttf")]
    [InlineData("Harbour Sans.ttf", "30169865670.ttf", "Harbour Sans Light.ttf")]
    public void InstalledFamilyPrefersItsOwnFaceOverARelative(string ownFile, string relativeFile, string lightFile) {
        byte[] source = Asset("Carlito-Regular.ttf");
        InFolder(root => {
            string own = Write(root, ownFile, WithNames(source, "Harbour Sans", "Harbour Sans", 400));
            string relative = Write(root, relativeFile, WithNames(source, "Harbour Sans Display", "Harbour Sans", 400));
            string light = Write(root, lightFile, WithNames(source, "Harbour Sans Light", "Harbour Sans", 300));

            string? First(string family, int weight) => OfficeTrueTypeFont.OrderFamilyFaces(
                family, new[] { relative, light, own }, new OfficeFontFaceDescriptor(weight))[0].SourcePath;
            Assert.Equal(own, First("Harbour Sans", 400));
            Assert.Equal(relative, First("Harbour Sans Display", 400));
            // Another weight of the family still comes from the face that has it.
            Assert.Equal(light, First("Harbour Sans", 300));
        });
    }

    [Fact]
    public void InstalledCffFamilyPrefersItsOwnFaceOverARelativeLoadedEarlier() {
        byte[] source = Asset("SourceSansPro-Regular.otf");
        InFolder(root => {
            string own = Write(root, "HarbourSans-Regular.otf", WithNames(source, "Harbour Sans", "Harbour Sans", 400));
            byte[] ownData = File.ReadAllBytes(own);
            string relative = Write(root, "HarbourSans-Display.otf", WithNames(source, "Harbour Sans Display", "Harbour Sans", 400));
            var fonts = new OfficeFontFaceCollection();
            foreach (string family in new[] { "Harbour Sans Display", "Harbour Sans" }) {
                Assert.True(fonts.TryAddInstalledCffFamily(family, OfficeFontFaceDescriptor.Regular, new[] { relative, own },
                    source.Length * 8, source.Length * 2, CancellationToken.None, out _, out string? error), error);
            }
            Assert.Equal(ownData, Assert.Single(fonts.Faces, face => face.FamilyName == "Harbour Sans").DataSnapshot);
        });
    }

    [Fact]
    public void LoadedCffRelativeIsReusedWhenTheOtherFacesExceedTheBudget() {
        byte[] source = Asset("SourceSansPro-Regular.otf");
        InFolder(root => {
            string light = Write(root, "HarbourSans-Light.otf", WithNames(source, "Harbour Sans Light", "Harbour Sans", 300));
            string own = Write(root, "HarbourSans-Regular.otf", WithNames(source, "Harbour Sans", "Harbour Sans", 400));
            string[] paths = { own, light };
            var requested = new OfficeFontFaceDescriptor(300);
            var fonts = new OfficeFontFaceCollection();
            void Add(string family, int budget) => Assert.True(fonts.TryAddInstalledCffFamily(family, requested, paths,
                budget, budget, CancellationToken.None, out _, out string? error), error);
            Add("Harbour Sans Light", source.Length * 8);
            // No room to read the regular face: the loaded light face already has the requested weight.
            Add("Harbour Sans", 1);
            Assert.All(fonts.Faces, face => Assert.Equal(300, face.Descriptor.Weight));
        });
    }

    [Fact]
    public void ExactCffFaceOfTheFamilyIsKeptWhenALaterFileExceedsTheBudget() {
        byte[] source = Asset("SourceSansPro-Regular.otf");
        InFolder(root => {
            string relative = Write(root, "HarbourSans-Display.otf", WithNames(source, "Harbour Sans Display", "Harbour Sans", 400));
            byte[] ownData = WithNames(source, "Harbour Sans", "Harbour Sans", 400);
            string own = Write(root, "HarbourSans-Regular.otf", ownData);
            byte[] bold = WithNames(source, "Harbour Sans", "Harbour Sans", 700);
            Array.Resize(ref bold, source.Length * 3);
            string large = Write(root, "HarbourSans-Bold.otf", bold);
            var fonts = new OfficeFontFaceCollection();
            foreach (string family in new[] { "Harbour Sans Display", "Harbour Sans" }) {
                Assert.True(fonts.TryAddInstalledCffFamily(family, OfficeFontFaceDescriptor.Regular, new[] { relative, own, large },
                    source.Length * 8, source.Length * 2, CancellationToken.None, out _, out string? error), error);
            }
            Assert.Equal(ownData, Assert.Single(fonts.Faces, face => face.FamilyName == "Harbour Sans").DataSnapshot);
        });
    }

    private static byte[] Asset(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", name));

    private static void InFolder(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO.FontFamilyRelatives", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try { test(root); }
        finally { Directory.Delete(root, recursive: true); }
    }

    private static string Write(string root, string name, byte[] data) {
        string path = Path.Combine(root, name);
        File.WriteAllBytes(path, data);
        return path;
    }

    /// <summary>Replaces the name table with a family (ID 1) and a typographic family (ID 16), and sets the weight.</summary>
    private static byte[] WithNames(byte[] source, string family, string typographicFamily, int weight) {
        byte[] first = Encoding.BigEndianUnicode.GetBytes(family), second = Encoding.BigEndianUnicode.GetBytes(typographicFamily);
        int start = (source.Length + 3) & ~3, length = 30 + first.Length + second.Length;
        var result = new byte[start + length];
        Array.Copy(source, result, source.Length);
        void Write16(int at, int value) { result[at] = (byte)(value >> 8); result[at + 1] = (byte)value; }
        void Write32(int at, int value) { Write16(at, value >> 16); Write16(at + 2, value); }
        void WriteName(int at, int id, int size, int offset) {
            Write16(at, 3); Write16(at + 2, 1); Write16(at + 4, 0x0409);
            Write16(at + 6, id); Write16(at + 8, size); Write16(at + 10, offset);
        }
        Write16(start + 2, 2); Write16(start + 4, 30);
        WriteName(start + 6, 1, first.Length, 0);
        WriteName(start + 18, 16, second.Length, first.Length);
        first.CopyTo(result, start + 30);
        second.CopyTo(result, start + 30 + first.Length);
        for (int record = 12; record < 12 + (source[4] * 256 + source[5]) * 16; record += 16) {
            string tag = Encoding.ASCII.GetString(source, record, 4);
            if (tag == "name") { Write32(record + 8, start); Write32(record + 12, length); }
            else if (tag == "OS/2") Write16((source[record + 9] << 16) + (source[record + 10] << 8) + source[record + 11] + 4, weight);
        }
        return result;
    }
}
