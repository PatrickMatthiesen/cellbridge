using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed class OcsBlobHashTests
{
    private const ulong Seed1 = 0x0123456789abcdefUL;
    private const ulong Seed2 = 0xfedcba9876543210UL;

    // Expected IDs come from Bob Jenkins's public-domain SpookyHash V2 C++ Hash128,
    // serialized as the first and second little-endian 64-bit results in padded Base64.
    [Theory]
    [InlineData(0, "GQn1a/wGJyPHUei0Ze5yiw==")]
    [InlineData(1, "Jh3ecNl3v6MbO1ATeMCFdQ==")]
    [InlineData(2, "SClvS9TwYkcdccBK5o/oBQ==")]
    [InlineData(3, "VhInW2DgpHZQkyhTtFEi0w==")]
    [InlineData(4, "Jwh+4UDrkW/yRIapofizGQ==")]
    [InlineData(5, "CJivW25vLJkYL2myCQwZfA==")]
    [InlineData(6, "oTnSTGenmSO6wLlDXzMRSw==")]
    [InlineData(7, "Z9y0m+hqCOd5yL0Ib/7f/g==")]
    [InlineData(8, "Ln5/0qGvw51iRmMiYy+aLg==")]
    [InlineData(9, "FJo7PGse4v61DR8A5UlisQ==")]
    [InlineData(10, "5fvDDc7EqtJJP45csTDSMw==")]
    [InlineData(11, "AOdUQP8vJEkgQIlxB02Dhg==")]
    [InlineData(12, "v5lYpEXW7EdjTnzpKyLV6g==")]
    [InlineData(13, "uJUW23l5qJEllB5zNGjPIA==")]
    [InlineData(14, "uopJXU9WoXq3S3RW79i8cw==")]
    [InlineData(15, "+tKHb0SRnfwLQ6/fUtilhw==")]
    [InlineData(16, "a5RYGOmq/njWeQgsdQb03w==")]
    [InlineData(17, "AwVhboVZKVHfF00MEOZUZA==")]
    [InlineData(31, "doL+nn2xGqlZrOUt10bYjw==")]
    [InlineData(32, "RBqeAdXnQtR9bZDgu60rFQ==")]
    [InlineData(33, "C1xNqROMa2qU1Ae3D03CoQ==")]
    [InlineData(95, "K0PYsXhutYRFqoSkVjEVDg==")]
    [InlineData(96, "2Tq9dGZH6bPLMbObA14uKg==")]
    [InlineData(97, "CuaXekbHmJ3H/Cz5WU0Lsw==")]
    [InlineData(191, "W6eJKDSP0uE8LhaSuj7BHw==")]
    [InlineData(192, "ZgsacSNez+UK5N32IVmhcg==")]
    [InlineData(193, "6CjXc8tVpn4GMUN30fEOgg==")]
    [InlineData(287, "KCwgs7uEmMbEIKbuDnx07g==")]
    [InlineData(288, "hbzgFFP/fJp6vg10ga7QOg==")]
    [InlineData(289, "kOixqCkriTZa/3LvT4cJXQ==")]
    [InlineData(4099, "1+u8r72CigwLjeEL6fp7Hg==")]
    public void MatchesReferenceAtEverySplit(int length, string expected)
    {
        AssertAllChunkings(length, expected, 0, 0);
    }

    [Theory]
    [InlineData(0, "mSdUn4G8UJZ/4IGLlCbR8A==")]
    [InlineData(7, "9fBYXkH0QMjE5hDJjUfYLQ==")]
    [InlineData(31, "SJjHQz0ivMIF9iqemucBTA==")]
    [InlineData(96, "InsFG4ZT8mTaLrfsWshszQ==")]
    [InlineData(191, "rmW0tLrfyNIB6o9PXmtY/w==")]
    [InlineData(192, "u5IcGT0s1tfKZP2uJzUckQ==")]
    [InlineData(193, "c1YiyLniV/6oUj0msxPHtQ==")]
    [InlineData(4099, "E8iivIsHtziayNmfkRdxig==")]
    public void MatchesSeededReferenceAtEverySplit(int length, string expected)
    {
        AssertAllChunkings(length, expected, Seed1, Seed2);
    }

    [Theory]
    [InlineData(1048576, "SfwJDzon7uq3TX5A9X39xg==", false)]
    [InlineData(5242897, "NfUdedGkd4ytB7uYuTyAWA==", true)]
    public void MatchesReferenceForLargeInput(int length, string expected, bool seeded)
    {
        byte[] buffer = CreateUnalignedInput(length);
        ReadOnlySpan<byte> input = buffer.AsSpan(1);
        OcsBlobHash contiguous = seeded ? new(Seed1, Seed2) : new();
        contiguous.Append(input);
        Assert.Equal(expected, contiguous.Finish());

        OcsBlobHash incremental = seeded ? new(Seed1, Seed2) : new();
        ReadOnlySpan<int> chunkSizes = [1, 94, 2, 95, 96, 97, 4093, 65537, 17];
        int chunk = 0;
        while (!input.IsEmpty)
        {
            int lengthToAppend = Math.Min(input.Length, chunkSizes[chunk % chunkSizes.Length]);
            incremental.Append(input[..lengthToAppend]);
            input = input[lengthToAppend..];
            chunk++;
        }

        Assert.Equal(expected, incremental.Finish());
    }

    [Fact]
    public void FinishCanBeRepeatedBetweenAppends()
    {
        byte[] buffer = CreateUnalignedInput(288);
        ReadOnlySpan<byte> input = buffer.AsSpan(1);
        OcsBlobHash hash = new();

        hash.Append(input[..191]);
        Assert.Equal("W6eJKDSP0uE8LhaSuj7BHw==", hash.Finish());

        hash.Append(input[191..287]);
        Assert.Equal("KCwgs7uEmMbEIKbuDnx07g==", hash.Finish());
        Assert.Equal("KCwgs7uEmMbEIKbuDnx07g==", hash.Finish());

        hash.Append(input[287..]);
        Assert.Equal("hbzgFFP/fJp6vg10ga7QOg==", hash.Finish());
    }

    private static void AssertAllChunkings(int length, string expected, ulong seed1, ulong seed2)
    {
        byte[] buffer = CreateUnalignedInput(length);
        ReadOnlySpan<byte> input = buffer.AsSpan(1);
        for (int split = 0; split <= input.Length; split++)
        {
            OcsBlobHash hash = new(seed1, seed2);
            hash.Append(input[..split]);
            hash.Append(ReadOnlySpan<byte>.Empty);
            hash.Append(input[split..]);
            Assert.Equal(expected, hash.Finish());
        }

        OcsBlobHash bytewise = new(seed1, seed2);
        for (int index = 0; index < input.Length; index++)
            bytewise.Append(input.Slice(index, 1));

        Assert.Equal(expected, bytewise.Finish());
    }

    private static byte[] CreateUnalignedInput(int length)
    {
        byte[] buffer = new byte[length + 1];
        for (int index = 0; index < length; index++)
            buffer[index + 1] = unchecked((byte)(index * 29 + (index >> 8) * 71 + 0x80));

        return buffer;
    }
}
