namespace CellBridge.Client;

internal sealed class PackageMemoryBudget(long limit)
{
    private long _remaining = limit;

    // A discarded optional tree retains no nodes. Limit the parse to the
    // remaining budget and charge its actual cost only when it succeeds.
    internal T ChargeOnSuccess<T>(Func<PackageMemoryBudget, T> parse)
    {
        var available = _remaining;
        var attempt = new PackageMemoryBudget(available);
        var result = parse(attempt);
        Charge(available - attempt._remaining);
        return result;
    }

    internal void Charge(long bytes)
    {
        if (bytes > _remaining)
            throw new InvalidDataException("The package exceeds the session memory budget.");
        _remaining -= bytes;
    }
}
