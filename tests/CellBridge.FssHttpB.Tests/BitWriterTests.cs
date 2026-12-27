namespace CellBridge.FssHttpB.Tests;

public sealed class BitWriterTests
{
    [Fact]
    public void WritesEveryFieldWidthAtEveryBitOffset()
    {
        const ulong value = 0xFEDCBA9876543210UL;
        for (int offset = 0; offset < 8; offset++)
        {
            for (int width = 0; width <= 64; width++)
            {
                var output = new BinaryWriterEx();
                var writer = new BitWriter(output);
                var bits = new List<bool>();
                writer.WriteBits(uint.MaxValue, offset);
                AppendBits(bits, uint.MaxValue, offset);
                if (width <= 32)
                    writer.WriteBits((uint)(value & uint.MaxValue), width);
                else
                    writer.WriteBits(value, width);
                AppendBits(bits, value, width);

                Assert.Equal(bits.Count / 8, output.Length);
                writer.Flush();
                writer.Flush();
                Assert.Equal(PackBytes(bits), output.ToArray());
            }
        }
    }

    [Fact]
    public void MatchesBitByBitPackingAcrossRandomizedWritesAndFlushes()
    {
        var random = new Random(6143);
        var output = new BinaryWriterEx();
        var writer = new BitWriter(output);
        var bits = new List<bool>();
        for (int i = 0; i < 2048; i++)
        {
            ulong value = ((ulong)random.NextInt64(1L << 32) << 32) | (ulong)random.NextInt64(1L << 32);
            int width = random.Next(65);
            writer.WriteBits(value, width);
            AppendBits(bits, value, width);
            int singleBit = random.Next();
            writer.WriteBit(singleBit);
            bits.Add((singleBit & 1) != 0);

            if (random.Next(9) == 0)
            {
                writer.Flush();
                while (bits.Count % 8 != 0)
                    bits.Add(false);
            }
            Assert.Equal(bits.Count / 8, output.Length);
        }

        writer.Flush();
        Assert.Equal(PackBytes(bits), output.ToArray());
    }

    [Fact]
    public void RejectsInvalidWidthsAndMasksBitsOutsideTheField()
    {
        var output = new BinaryWriterEx();
        var writer = new BitWriter(output);
        writer.WriteBits(uint.MaxValue, 3);
        Assert.Throws<ArgumentOutOfRangeException>("count", () => writer.WriteBits(0u, -1));
        Assert.Throws<ArgumentOutOfRangeException>("count", () => writer.WriteBits(0u, 33));
        Assert.Throws<ArgumentOutOfRangeException>("count", () => writer.WriteBits(0UL, -1));
        Assert.Empty(output.ToArray());
        writer.Flush();
        Assert.Equal(new byte[] { 0x07 }, output.ToArray());
        Assert.Throws<ArgumentOutOfRangeException>("count", () => writer.WriteBits(0UL, 65));
    }

    private static void AppendBits(List<bool> bits, ulong value, int width)
    {
        for (int i = 0; i < width; i++)
            bits.Add((value & (1UL << i)) != 0);
    }

    private static byte[] PackBytes(List<bool> bits)
    {
        var bytes = new byte[(bits.Count + 7) / 8];
        for (int i = 0; i < bits.Count; i++)
        {
            if (bits[i])
                bytes[i / 8] |= (byte)(1 << (i % 8));
        }
        return bytes;
    }
}
