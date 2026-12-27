using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using CellBridge.Storage.PostgreSql;

namespace CellBridge.Storage.Tests;

[Collection("PostgreSQL")]
public sealed class PostgreSqlStreamedContentTests
{
    private const int ChunkSize = 65536;
    private const int SpoolLimit = 4 * ChunkSize;

    [PostgreSqlFact]
    public Task PartialReadsKeepExactChunksAcrossTheSpillThresholdAndDeduplicate() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            var store = new PostgreSqlContentStore(source);
            (bool Seekable, int Length)[] cases =
                [(false, 0), (false, ChunkSize + 19), (false, SpoolLimit), (false, SpoolLimit + 1), (true, SpoolLimit + 19)];
            foreach (var (seekable, length) in cases)
            {
                var offset = seekable ? 23 : 0;
                var bytes = RandomNumberGenerator.GetBytes(offset + length);
                var expected = bytes[offset..];
                using var input = new PartialReadStream(bytes, seekable, offset);
                var handle = await store.WriteAsync(input);
                Assert.Equal(length, handle.Length);
                Assert.Equal(Convert.ToHexStringLower(SHA256.HashData(expected)), handle.Key);
                Assert.Equal(expected, await store.ReadVerifiedAsync(handle));
                Assert.Equal(seekable ? 1 : 0, input.Rewinds);
                if (seekable) Assert.Equal(bytes.Length, input.Position);

                using var duplicate = new PartialReadStream(bytes, seekable: true, offset);
                Assert.Equal(handle, await store.WriteAsync(duplicate));
                Assert.Equal(0, duplicate.Rewinds);

                await using var command = source.CreateCommand("""
                    SELECT ordinal, octet_length(bytes) FROM cellbridge_chunks WHERE object_key=$1 ORDER BY ordinal
                    """);
                command.Parameters.AddWithValue(handle.Key);
                await using var chunks = await command.ExecuteReaderAsync();
                for (var ordinal = 0; ordinal * ChunkSize < length; ordinal++)
                {
                    Assert.True(await chunks.ReadAsync());
                    Assert.Equal(ordinal, chunks.GetInt32(0));
                    Assert.Equal(Math.Min(ChunkSize, length - ordinal * ChunkSize), chunks.GetInt32(1));
                }
                Assert.False(await chunks.ReadAsync());
            }
            await using var count = source.CreateCommand("SELECT count(*) FROM cellbridge_objects");
            Assert.Equal((long)cases.Length, await count.ExecuteScalarAsync());
        });

    [PostgreSqlFact]
    public Task SeekableReplayChangesRollBackTheObjectAndPreviouslyStagedChunks() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            var store = new PostgreSqlContentStore(source);
            var bytes = RandomNumberGenerator.GetBytes(16 * ChunkSize + 19);
            foreach (var lengthChange in new[] { -1, 0, 1 })
            {
                using var input = new PartialReadStream(bytes, seekable: true, onRewind: stream =>
                {
                    if (lengthChange == 0) stream.GetBuffer()[bytes.Length - 1] ^= 0x80;
                    else stream.SetLength(bytes.Length + lengthChange);
                });
                await Assert.ThrowsAsync<IOException>(() => store.WriteAsync(input).AsTask());
                Assert.Equal(1, input.Rewinds);

                await using var command = source.CreateCommand("""
                    SELECT (SELECT count(*) FROM cellbridge_objects), (SELECT count(*) FROM cellbridge_chunks)
                    """);
                await using var counts = await command.ExecuteReaderAsync();
                Assert.True(await counts.ReadAsync());
                Assert.Equal(0, counts.GetInt64(0));
                Assert.Equal(0, counts.GetInt64(1));
            }

            var handle = await store.WriteAsync(new MemoryStream(bytes));
            Assert.Equal(bytes, await store.ReadVerifiedAsync(handle));
        });

    [PostgreSqlFact]
    public Task OversizedNonSeekableStreamsDoNotPublishContent() =>
        BudgetAndQueryTests.WithDatabase(new(), async source =>
        {
            foreach (var maximum in new[] { 17, SpoolLimit + 19 })
            {
                var store = new PostgreSqlContentStore(source, maxObjectBytes: maximum);
                using var input = new PartialReadStream(new byte[maximum + 1], seekable: false);
                await Assert.ThrowsAsync<StorageQuotaExceededException>(() => store.WriteAsync(input).AsTask());
            }
            await using var count = source.CreateCommand("SELECT count(*) FROM cellbridge_objects");
            Assert.Equal(0L, await count.ExecuteScalarAsync());
        });

    private sealed class PartialReadStream : MemoryStream
    {
        private readonly bool seekable;
        private readonly Action<MemoryStream>? onRewind;

        public PartialReadStream(byte[] bytes, bool seekable, int offset = 0, Action<MemoryStream>? onRewind = null)
            : base(bytes.Length + 1)
        {
            this.seekable = seekable;
            this.onRewind = onRewind;
            Write(bytes);
            base.Position = offset;
        }

        public int Rewinds { get; private set; }
        public override bool CanSeek => seekable && base.CanSeek;
        public override long Length => seekable ? base.Length : throw new NotSupportedException();
        public override long Position
        {
            get => seekable ? base.Position : throw new NotSupportedException();
            set
            {
                if (!seekable) throw new NotSupportedException();
                base.Position = value;
                Rewinds++;
                onRewind?.Invoke(this);
            }
        }

        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            base.ReadAsync(buffer[..Math.Min(buffer.Length, 7907)], cancellationToken);
    }
}
