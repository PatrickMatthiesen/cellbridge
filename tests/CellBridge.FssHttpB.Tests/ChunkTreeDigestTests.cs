using System.Security.Cryptography;
using System.Text;

namespace CellBridge.FssHttpB.Tests;

public sealed class ChunkTreeDigestTests
{
    [Fact]
    public void DigestBindsLeafLengthsOrderAndCountIncludingAnOddFinalLeaf()
    {
        var a = Leaf("abc");
        var b = Leaf("defg");
        var c = Leaf("hi");
        var digest = ChunkTreeDigest.Compute([a, b, c]);
        Assert.Equal("1612019accf2eb518d97e7a94f506978066e1da9d3e8e4380304b7b4e9aa7b24", digest);
        Assert.NotEqual(digest, ChunkTreeDigest.Compute([b, a, c]));
        Assert.NotEqual(digest, ChunkTreeDigest.Compute([a, b, c, c]));
        Assert.NotEqual(digest, ChunkTreeDigest.Compute([(2, a.Hash), (5, b.Hash), c]));
        Assert.NotEqual(digest, ChunkTreeDigest.ComputeSingleChunk("abcdefghi"u8));
        Assert.Equal(ChunkTreeDigest.Compute([a]), ChunkTreeDigest.ComputeSingleChunk("abc"u8));
        Assert.Equal(digest, ChunkTreeDigest.Compute([a, Leaf(""), b, c]));
        Assert.Equal("289257e096fa0f820bb28286eda810383f7642374a0d67eeeb322fdc94ac1222",
            ChunkTreeDigest.Compute([]));
    }

    [Theory]
    [InlineData(1, "cb3fa32903027d5e175aec7847dee6d3b66db40db98cc8b7f5290c75969df7af")]
    [InlineData(2, "1de5165c2875db13d69b1bd941535d8fb3d5f06f13dcb7670c160937b1f9df84")]
    [InlineData(7, "a3be2c55dafdb4210aee012a4cb09e0b0f7c5319b498540ff24cc9ef08471f50")]
    [InlineData(8, "5cce8f393a3dbc6794124cb2e41289f75129efaeb19681bc9d3f8a72ee826ec0")]
    [InlineData(9, "9655e5de7e741590b8bf863c0de1f477c1324c120c2e92d991039bc986cee19f")]
    [InlineData(65, "13e125e5dd92e51e52e07ece205e204e87da2ebf42fba9e590590050f45ed859")]
    [InlineData(257, "3f1f1343265ed595ff625145ab61b55db22af25df75d31bebb20265cb806b6b7")]
    [InlineData(1023, "db5185cdcf79bcff61b8442d112abb2d1e52604c8390bee4ad30b654a168a265")]
    public void TreeMatchesLevelByLevelVectorsForCompleteAndUnevenWidths(int count, string expected) =>
        Assert.Equal(expected, ChunkTreeDigest.Compute(Enumerable.Range(0, count)
            .Select(i => Leaf(i.ToString(System.Globalization.CultureInfo.InvariantCulture)))));

    [Fact]
    public void RejectsInvalidLeafMetadata()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => ChunkTreeDigest.Compute([(-1, Leaf("a").Hash)]));
        Assert.Throws<ArgumentException>(() => ChunkTreeDigest.Compute([(1, new string('z', 64))]));
        Assert.Throws<ArgumentException>(() => ChunkTreeDigest.Compute([(1, "ab")]));
    }

    private static (int Length, string Hash) Leaf(string text) =>
        (text.Length, Convert.ToHexStringLower(SHA256.HashData(Encoding.ASCII.GetBytes(text))));
}
