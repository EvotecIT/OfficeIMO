using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderAdmissionLimitPipelineTests {
    [Theory]
    [InlineData(OfficeDocumentProcessorFailureBehavior.Throw, false)]
    [InlineData(OfficeDocumentProcessorFailureBehavior.StopWithDiagnostic, false)]
    [InlineData(OfficeDocumentProcessorFailureBehavior.ContinueWithDiagnostic, false)]
    [InlineData(OfficeDocumentProcessorFailureBehavior.Throw, true)]
    [InlineData(OfficeDocumentProcessorFailureBehavior.StopWithDiagnostic, true)]
    [InlineData(OfficeDocumentProcessorFailureBehavior.ContinueWithDiagnostic, true)]
    public async Task NativeAdmissionCannotBecomeAProcessorDiagnosticOrWrapper(
        OfficeDocumentProcessorFailureBehavior behavior, bool asynchronous) {
        var native = new InvalidDataException("Native admission cause");
        var admission = ReaderLimit.NotAdmitted("OpenDocument.MaxCompressionRatio", 2, 3, native);
        bool laterRan = false;
        var pipeline = new OfficeDocumentProcessorPipelineBuilder()
            .Add(new DelegateOfficeDocumentProcessor("nested-admission", (_, _) => throw admission))
            .Add(new DelegateOfficeDocumentProcessor("later", (document, _) => { laterRan = true; return document; }))
            .Build();
        var options = new OfficeDocumentProcessingOptions { FailureBehavior = behavior };
        OfficeLimitExceededException result = asynchronous
            ? await Assert.ThrowsAsync<OfficeLimitExceededException>(() => pipeline.ProcessAsync(new OfficeDocumentReadResult(), options))
            : Assert.Throws<OfficeLimitExceededException>(() => pipeline.Process(new OfficeDocumentReadResult(), options));
        Assert.Same(admission, result);
        Assert.Same(native, result.InnerException);
        Assert.Equal(2, result.Limit);
        Assert.Equal(3, result.Actual);
        Assert.False(laterRan);
    }
}
