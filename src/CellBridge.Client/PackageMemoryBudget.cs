namespace CellBridge.Client;

internal sealed class PackageMemoryBudget(long limit)
{
    private long _remaining = limit;

    internal void Charge(long bytes)
    {
        if (bytes > _remaining)
            throw new InvalidDataException("The package exceeds the session memory budget.");
        _remaining -= bytes;
    }
}
