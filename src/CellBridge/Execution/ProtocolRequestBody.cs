using System.Buffers;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

internal static class ProtocolRequestBody
{
    // Keep the first four blocks in memory and spool the rest privately. MTOM
    // views borrow the final exact-sized array and can outlive every buffer rental.
    public static async Task<byte[]> ReadAsync(Stream source, long maximum, CancellationToken cancellationToken)
    {
        const int blockSize = 64 * 1024;
        const int memoryBlocks = 4;
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        maximum = Math.Min(maximum, Array.MaxLength);
        var blocks = new byte[memoryBlocks + 1][];
        FileStream? spool = null;
        int length = 0;
        try
        {
            while (true)
            {
                var count = (int)Math.Min(blockSize, maximum - length + 1);
                var index = Math.Min(length / blockSize, memoryBlocks);
                var block = blocks[index] ??= ArrayPool<byte>.Shared.Rent(count);
                var read = await source.ReadAtLeastAsync(block.AsMemory(0, count), count,
                    throwOnEndOfStream: false, cancellationToken);
                if (read > maximum - length) throw new RequestBodyLimitException();
                if (index == memoryBlocks && read != 0)
                {
                    spool ??= ConfidentialFileSystem.CreateFile(Path.Combine(Path.GetTempPath(), "cellbridge-request-" + Guid.NewGuid().ToString("N")),
                        options: FileOptions.Asynchronous | FileOptions.DeleteOnClose, bufferSize: 1);
                    await spool.WriteAsync(block.AsMemory(0, read), cancellationToken);
                }
                length += read;
                if (read < blockSize) break;
            }

            var bytes = GC.AllocateUninitializedArray<byte>(length);
            var buffered = Math.Min(length, memoryBlocks * blockSize);
            for (int offset = 0; offset < buffered; offset += blockSize)
                blocks[offset / blockSize].AsSpan(0, Math.Min(blockSize, buffered - offset)).CopyTo(bytes.AsSpan(offset));
            if (spool is not null)
            {
                spool.Position = 0;
                await spool.ReadExactlyAsync(bytes.AsMemory(buffered), cancellationToken);
            }
            return bytes;
        }
        finally
        {
            foreach (var block in blocks)
                if (block is not null) ArrayPool<byte>.Shared.Return(block, clearArray: true);
            if (spool is not null) await spool.DisposeAsync();
        }
    }

    internal sealed class RequestBodyLimitException : IOException;
}
