namespace OfficeIMO.IWork.Tests;

/// <summary>Asserts that an iWork operation stopped at the configured limit the caller can raise.</summary>
internal static class IWorkLimitAssert {
    internal static OfficeLimitExceededException Throws(string limitName, Func<object?> testCode) =>
        Check(limitName, Assert.Throws<OfficeLimitExceededException>(testCode));

    internal static OfficeLimitExceededException Throws(string limitName, Action testCode) =>
        Check(limitName, Assert.Throws<OfficeLimitExceededException>(testCode));

    private static OfficeLimitExceededException Check(string limitName, OfficeLimitExceededException exception) {
        Assert.Equal(OfficeLimitOwners.IWork, exception.Owner);
        Assert.Equal(limitName, exception.LimitName);
        return exception;
    }
}
