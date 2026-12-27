using CellBridge.Storage.Abstractions;

namespace CellBridge.FssHttp.Tests;

public sealed class OperatorCommandTests
{
    [Fact]
    public void StorageErrorsGiveDistinctAdviceWithoutProviderDetails()
    {
        const string sensitive = "Password=hidden; /private/archive.zip; manifest subject";
        var provider = new IOException(sensitive);
        (IOException Error, string Advice)[] cases =
        [
            (new StorageCorruptionException(sensitive, provider), "integrity"),
            (new StorageQuotaExceededException(sensitive, 101, 100), "quota"),
            (new RecoveryConflictException(sensitive), "trusted context"),
            (new StorageUnavailableException(sensitive, provider), "schema"),
            (new StorageUnavailableException("The recovery commit outcome is unknown. " + sensitive, provider), "verify the operation receipt"),
            (provider, "paths and permissions"),
        ];
        foreach (var (error, advice) in cases)
        {
            var message = OperatorCommand.DescribeIOException(error);
            Assert.Contains(advice, message);
            Assert.DoesNotContain("hidden", message);
            Assert.DoesNotContain("/private", message);
            Assert.DoesNotContain("manifest subject", message);
        }
    }
}
