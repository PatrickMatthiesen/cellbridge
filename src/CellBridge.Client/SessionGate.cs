using System.Threading.Channels;

namespace CellBridge.Client;

// A single permit serializes asynchronous operations. No wait handle or disposable
// lifetime is needed in adapters over caller-owned document sessions.
internal sealed class SessionGate
{
    private readonly Channel<byte> _permit = Channel.CreateBounded<byte>(1);

    internal SessionGate() => Release();

    internal bool TryEnter() => _permit.Reader.TryRead(out _);

    internal Task WaitAsync(CancellationToken cancellationToken = default) =>
        _permit.Reader.ReadAsync(cancellationToken).AsTask();

    internal void Release()
    {
        if (!_permit.Writer.TryWrite(0))
            throw new InvalidOperationException("The session gate was already released.");
    }
}
