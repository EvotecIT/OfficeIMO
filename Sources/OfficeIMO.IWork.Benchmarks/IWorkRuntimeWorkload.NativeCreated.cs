using System.Security.Cryptography;

namespace OfficeIMO.IWork.Benchmarks;

public sealed partial class IWorkRuntimeWorkload {
    private readonly IWorkKeynoteDocument? _createdNativeDocument;

    /// <summary>Creates a scalable native package with the OfficeIMO writer outside measurement.</summary>
    /// <remarks>This is owned-producer scale evidence, separate from independent Apple fixtures.</remarks>
    public static IWorkRuntimeWorkload CreateNativeKeynote(int slides) => new(slides);

    private IWorkRuntimeWorkload(int slides) {
        ArgumentOutOfRangeException.ThrowIfLessThan(slides, 1);
        _kind = IWorkDocumentKind.Keynote;
        _units = slides;
        _createdNativeDocument = IWorkKeynoteDocument.Create();
        for (int index = 1; index <= slides; index++)
            _createdNativeDocument.AddSlide().AddText(IWorkScaleInput.Text(index), OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(920), OfficeLength.Points(100));
        _input = _createdNativeDocument.ToBytes();
        InputSha256 = Convert.ToHexString(SHA256.HashData(_input));
    }
}
