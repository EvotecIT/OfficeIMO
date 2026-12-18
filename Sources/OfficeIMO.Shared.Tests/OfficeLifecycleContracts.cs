using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class OfficeLifecycleContractTests {
    [Fact]
    public void LifecycleOptionsUseSafeExplicitReadWriteDefaults() {
        var createOptions = new OfficeCreateOptions();
        var loadOptions = new OfficeLoadOptions();

        Assert.Equal(OfficeDocumentPersistenceMode.Explicit, createOptions.PersistenceMode);
        Assert.Equal(OfficeDocumentPersistenceMode.Explicit, loadOptions.PersistenceMode);
        Assert.Equal(OfficeDocumentAccessMode.ReadWrite, loadOptions.AccessMode);
    }
}
