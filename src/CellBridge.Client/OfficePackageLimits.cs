namespace CellBridge.Client;

internal readonly record struct OfficePackageLimits
{
    internal const long DefaultPackageBytes = 128L * 1024 * 1024;
    internal const long DefaultSessionBytes = 512L * 1024 * 1024;

    public OfficePackageLimits() { }

    internal long MaxPackageBytes { get; init; } = DefaultPackageBytes;
    internal long MaxExpandedBytes { get; init; } = DefaultPackageBytes;
    internal long MaxSessionBytes { get; init; } = DefaultSessionBytes;
    internal int MaxEntries { get; init; } = ushort.MaxValue - 1;
    internal long MaxPartBytes { get; init; } = long.MaxValue;
    internal int MaxXmlDepth { get; init; } = 128;
}
