using System.Buffers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol;
using ModelContextProtocol.Protocol;

namespace CellBridge.Mcp.AspNetCore;

internal static class McpJson
{
    private const int MaxBytes = 256 * 1024;
    private const string CommandError = "The Office command is too large. Supply less document content.";
    private const string ResponseError = "The Office tool response is too large. Request less document content.";

    // Hash only committed bytes. The writer can reuse the same scratch space for each chunk.
    public static string Fingerprint<T>(T value, JsonSerializerOptions? commandOptions = null)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        using var buffer = new Buffer(hash, commandOptions is null ? null : CommandError);
        buffer.Serialize(value, commandOptions);
        return Convert.ToHexString(hash.GetHashAndReset());
    }

    public static void CheckCommandSize<T>(T value, JsonSerializerOptions options)
    {
        using var buffer = new Buffer(null, CommandError);
        buffer.Serialize(value, options);
    }

    public static CallToolResult Response<T>(T value, JsonSerializerOptions? options = null)
    {
        // The MCP protocol needs both representations. Encode the DTO once, then use the
        // same bounded UTF-8 bytes for structured content and the text fallback.
        using var buffer = new Buffer(null, ResponseError, retain: true);
        buffer.Serialize(value, options ?? McpJsonUtilities.DefaultOptions);
        return new CallToolResult
        {
            StructuredContent = JsonElement.Parse(buffer.WrittenSpan),
            Content = [new TextContentBlock { Text = Encoding.UTF8.GetString(buffer.WrittenSpan) }],
        };
    }

    // Sync and write outcomes must survive an oversized detail list. On overflow, measure
    // complete items against the truncated envelope, including the commas between items.
    public static CallToolResult ResponseWithTruncation<T, TItem>(T value, IReadOnlyList<TItem> items,
        Func<IReadOnlyList<TItem>, T> truncated)
    {
        try { return Response(value); }
        catch (SizeLimitException)
        {
            var count = FittingCount(truncated([]), items);
            return Response(truncated(items.Take(count).ToArray()));
        }
    }

    private static int FittingCount<T, TItem>(T envelope, IReadOnlyList<TItem> items)
    {
        using var buffer = new Buffer(null, ResponseError);
        buffer.Serialize(envelope, McpJsonUtilities.DefaultOptions);
        var count = 0;
        foreach (var item in items)
        {
            try { buffer.Serialize(item, McpJsonUtilities.DefaultOptions); }
            catch (SizeLimitException) { break; }
            if (buffer.WrittenCount > MaxBytes - count)
                break;
            count++;
        }
        return count;
    }

    private sealed class SizeLimitException(string message) : McpException(message);

    private sealed class Buffer(IncrementalHash? hash, string? error, bool retain = false) : IBufferWriter<byte>, IDisposable
    {
        private byte[] _bytes = [];
        private int _written;
        public int WrittenCount => _written;
        private int Offset => retain ? _written : 0;
        public ReadOnlySpan<byte> WrittenSpan => _bytes.AsSpan(0, Offset);

        public void Serialize<T>(T value, JsonSerializerOptions? options)
        {
            using var writer = new Utf8JsonWriter(this);
            JsonSerializer.Serialize(writer, value, options);
        }

        public void Advance(int count)
        {
            if (error is not null && count > MaxBytes - _written)
                throw new SizeLimitException(error);
            hash?.AppendData(_bytes.AsSpan(0, count));
            _written = checked(_written + count);
        }

        public Memory<byte> GetMemory(int sizeHint = 0)
        {
            sizeHint = Math.Max(sizeHint, 1);
            // Utf8JsonWriter reserves for worst-case escaping. Enforce the exact limit in
            // Advance, while bounding speculative allocations for a single large token.
            if (error is not null && sizeHint > 6 * MaxBytes + 4096)
                throw new SizeLimitException(error);
            if (_bytes.Length - Offset < sizeHint)
            {
                var larger = ArrayPool<byte>.Shared.Rent(checked(Offset + sizeHint));
                WrittenSpan.CopyTo(larger);
                ReturnBuffer();
                _bytes = larger;
            }
            return _bytes.AsMemory(Offset);
        }

        public Span<byte> GetSpan(int sizeHint = 0) => GetMemory(sizeHint).Span;

        public void Dispose() => ReturnBuffer();

        private void ReturnBuffer()
        {
            if (_bytes.Length > 0)
                ArrayPool<byte>.Shared.Return(_bytes, clearArray: true);
        }
    }
}
