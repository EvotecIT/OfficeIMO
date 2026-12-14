namespace OfficeIMO.Publisher.Tests;

/// <summary>Asserts that a Publisher operation stopped at the configured limit the caller can raise.</summary>
internal static class PublisherLimitAssert {
    internal static OfficeLimitExceededException Throws(string limitName, Func<object?> testCode) =>
        Check(limitName, Assert.Throws<OfficeLimitExceededException>(testCode));

    internal static OfficeLimitExceededException Throws(string limitName, Action testCode) =>
        Check(limitName, Assert.Throws<OfficeLimitExceededException>(testCode));

    internal static OfficeLimitExceededException Check(string limitName, OfficeLimitExceededException exception) {
        Assert.Equal(OfficeLimitOwners.Publisher, exception.Owner);
        Assert.Equal(limitName, exception.LimitName);
        return exception;
    }
}
