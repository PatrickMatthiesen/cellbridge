using System.Buffers.Binary;
using System.Numerics;
using System.Runtime.CompilerServices;

namespace CellBridge.FssHttpB.OfficeCollaboration;

// SpookyHash V2 by Bob Jenkins, public domain.
// Adapted from https://burtleburtle.net/bob/hash/spooky.html.
// Noncryptographic checksum for native Office Collaboration blob IDs.
internal sealed class OcsBlobHash
{
    private const int WordSize = sizeof(ulong);
    private const int BlockSize = 12 * WordSize;
    private const int ShortLimit = 2 * BlockSize;
    private const ulong Constant = 0xdeadbeefdeadbeefUL;

    [InlineArray(ShortLimit)]
    private struct Remainder
    {
        private byte first;
    }

    private Remainder _buffer;
    private LongState _state;
    private int _buffered;
    private bool _hasLongState;

    public OcsBlobHash(ulong seed1 = 0, ulong seed2 = 0)
    {
        _state = new LongState(seed1, seed2);
    }

    public void Append(ReadOnlySpan<byte> bytes)
    {
        // Keep all input until we can choose the long variant. After that, keep only the partial block.
        int bufferSpace = (_hasLongState ? BlockSize : ShortLimit) - _buffered;
        if (bytes.Length < bufferSpace)
        {
            bytes.CopyTo(_buffer[_buffered..]);
            _buffered += bytes.Length;
            return;
        }

        if (_buffered != 0)
        {
            bytes[..bufferSpace].CopyTo(_buffer[_buffered..]);
            _state.Mix(_buffer);
            if (!_hasLongState)
                _state.Mix(_buffer[BlockSize..]);

            bytes = bytes[bufferSpace..];
        }

        _hasLongState = true;
        while (bytes.Length >= BlockSize)
        {
            _state.Mix(bytes);
            bytes = bytes[BlockSize..];
        }

        bytes.CopyTo(_buffer);
        _buffered = bytes.Length;
    }

    public string Finish()
    {
        var (first, second) = _state.Result;
        if (_hasLongState)
        {
            // The final block is zero-padded with the remainder length in its last byte.
            Span<byte> tail = stackalloc byte[BlockSize];
            _buffer[.._buffered].CopyTo(tail);
            tail[_buffered..].Clear();
            tail[^1] = (byte)_buffered;

            LongState state = _state;
            state.End(tail);
            (first, second) = state.Result;
        }
        else
        {
            ShortHash(_buffer[.._buffered], ref first, ref second);
        }

        Span<byte> id = stackalloc byte[2 * WordSize];
        BinaryPrimitives.WriteUInt64LittleEndian(id, first);
        BinaryPrimitives.WriteUInt64LittleEndian(id[WordSize..], second);
        return Convert.ToBase64String(id);
    }

    private static ulong ReadWord(ReadOnlySpan<byte> bytes, int wordIndex) =>
        BinaryPrimitives.ReadUInt64LittleEndian(bytes[(wordIndex * WordSize)..]);

    private static void ShortHash(ReadOnlySpan<byte> bytes, ref ulong a, ref ulong b)
    {
        unchecked
        {
            ulong c = Constant;
            ulong d = Constant;
            int length = bytes.Length;
            while (bytes.Length >= 4 * WordSize)
            {
                c += ReadWord(bytes, 0);
                d += ReadWord(bytes, 1);
                ShortMix(ref a, ref b, ref c, ref d);
                a += ReadWord(bytes, 2);
                b += ReadWord(bytes, 3);
                bytes = bytes[(4 * WordSize)..];
            }

            if (bytes.Length >= 2 * WordSize)
            {
                c += ReadWord(bytes, 0);
                d += ReadWord(bytes, 1);
                ShortMix(ref a, ref b, ref c, ref d);
                bytes = bytes[(2 * WordSize)..];
            }

            d += (ulong)length << 56;
            if (bytes.IsEmpty)
            {
                c += Constant;
                d += Constant;
            }
            else
            {
                Span<byte> tail = stackalloc byte[2 * WordSize];
                bytes.CopyTo(tail);
                tail[bytes.Length..].Clear();
                c += ReadWord(tail, 0);
                d += ReadWord(tail, 1);
            }

            ShortEnd(ref a, ref b, ref c, ref d);
        }
    }

    private static void ShortMix(ref ulong a, ref ulong b, ref ulong c, ref ulong d)
    {
        unchecked
        {
            c = BitOperations.RotateLeft(c, 50);
            c += d;
            a ^= c;
            d = BitOperations.RotateLeft(d, 52);
            d += a;
            b ^= d;
            a = BitOperations.RotateLeft(a, 30);
            a += b;
            c ^= a;
            b = BitOperations.RotateLeft(b, 41);
            b += c;
            d ^= b;

            c = BitOperations.RotateLeft(c, 54);
            c += d;
            a ^= c;
            d = BitOperations.RotateLeft(d, 48);
            d += a;
            b ^= d;
            a = BitOperations.RotateLeft(a, 38);
            a += b;
            c ^= a;
            b = BitOperations.RotateLeft(b, 37);
            b += c;
            d ^= b;

            c = BitOperations.RotateLeft(c, 62);
            c += d;
            a ^= c;
            d = BitOperations.RotateLeft(d, 34);
            d += a;
            b ^= d;
            a = BitOperations.RotateLeft(a, 5);
            a += b;
            c ^= a;
            b = BitOperations.RotateLeft(b, 36);
            b += c;
            d ^= b;
        }
    }

    private static void ShortEnd(ref ulong a, ref ulong b, ref ulong c, ref ulong d)
    {
        unchecked
        {
            d ^= c;
            c = BitOperations.RotateLeft(c, 15);
            d += c;
            a ^= d;
            d = BitOperations.RotateLeft(d, 52);
            a += d;
            b ^= a;
            a = BitOperations.RotateLeft(a, 26);
            b += a;
            c ^= b;
            b = BitOperations.RotateLeft(b, 51);
            c += b;

            d ^= c;
            c = BitOperations.RotateLeft(c, 28);
            d += c;
            a ^= d;
            d = BitOperations.RotateLeft(d, 9);
            a += d;
            b ^= a;
            a = BitOperations.RotateLeft(a, 47);
            b += a;
            c ^= b;
            b = BitOperations.RotateLeft(b, 54);
            c += b;

            d ^= c;
            c = BitOperations.RotateLeft(c, 32);
            d += c;
            a ^= d;
            d = BitOperations.RotateLeft(d, 25);
            a += d;
            b ^= a;
            a = BitOperations.RotateLeft(a, 63);
            b += a;
        }
    }

    private struct LongState
    {
        private ulong _h0, _h1, _h2, _h3, _h4, _h5, _h6, _h7, _h8, _h9, _h10, _h11;

        public LongState(ulong seed1, ulong seed2)
        {
            _h0 = _h3 = _h6 = _h9 = seed1;
            _h1 = _h4 = _h7 = _h10 = seed2;
            _h2 = _h5 = _h8 = _h11 = Constant;
        }

        public readonly (ulong First, ulong Second) Result => (_h0, _h1);

        public void Mix(ReadOnlySpan<byte> block)
        {
            unchecked
            {
                _h0 += ReadWord(block, 0);
                _h2 ^= _h10;
                _h11 ^= _h0;
                _h0 = BitOperations.RotateLeft(_h0, 11);
                _h11 += _h1;

                _h1 += ReadWord(block, 1);
                _h3 ^= _h11;
                _h0 ^= _h1;
                _h1 = BitOperations.RotateLeft(_h1, 32);
                _h0 += _h2;

                _h2 += ReadWord(block, 2);
                _h4 ^= _h0;
                _h1 ^= _h2;
                _h2 = BitOperations.RotateLeft(_h2, 43);
                _h1 += _h3;

                _h3 += ReadWord(block, 3);
                _h5 ^= _h1;
                _h2 ^= _h3;
                _h3 = BitOperations.RotateLeft(_h3, 31);
                _h2 += _h4;

                _h4 += ReadWord(block, 4);
                _h6 ^= _h2;
                _h3 ^= _h4;
                _h4 = BitOperations.RotateLeft(_h4, 17);
                _h3 += _h5;

                _h5 += ReadWord(block, 5);
                _h7 ^= _h3;
                _h4 ^= _h5;
                _h5 = BitOperations.RotateLeft(_h5, 28);
                _h4 += _h6;

                _h6 += ReadWord(block, 6);
                _h8 ^= _h4;
                _h5 ^= _h6;
                _h6 = BitOperations.RotateLeft(_h6, 39);
                _h5 += _h7;

                _h7 += ReadWord(block, 7);
                _h9 ^= _h5;
                _h6 ^= _h7;
                _h7 = BitOperations.RotateLeft(_h7, 57);
                _h6 += _h8;

                _h8 += ReadWord(block, 8);
                _h10 ^= _h6;
                _h7 ^= _h8;
                _h8 = BitOperations.RotateLeft(_h8, 55);
                _h7 += _h9;

                _h9 += ReadWord(block, 9);
                _h11 ^= _h7;
                _h8 ^= _h9;
                _h9 = BitOperations.RotateLeft(_h9, 54);
                _h8 += _h10;

                _h10 += ReadWord(block, 10);
                _h0 ^= _h8;
                _h9 ^= _h10;
                _h10 = BitOperations.RotateLeft(_h10, 22);
                _h9 += _h11;

                _h11 += ReadWord(block, 11);
                _h1 ^= _h9;
                _h10 ^= _h11;
                _h11 = BitOperations.RotateLeft(_h11, 46);
                _h10 += _h0;
            }
        }

        public void End(ReadOnlySpan<byte> block)
        {
            unchecked
            {
                _h0 += ReadWord(block, 0);
                _h1 += ReadWord(block, 1);
                _h2 += ReadWord(block, 2);
                _h3 += ReadWord(block, 3);
                _h4 += ReadWord(block, 4);
                _h5 += ReadWord(block, 5);
                _h6 += ReadWord(block, 6);
                _h7 += ReadWord(block, 7);
                _h8 += ReadWord(block, 8);
                _h9 += ReadWord(block, 9);
                _h10 += ReadWord(block, 10);
                _h11 += ReadWord(block, 11);
            }

            EndPartial();
            EndPartial();
            EndPartial();
        }

        private void EndPartial()
        {
            unchecked
            {
                _h11 += _h1;
                _h2 ^= _h11;
                _h1 = BitOperations.RotateLeft(_h1, 44);
                _h0 += _h2;
                _h3 ^= _h0;
                _h2 = BitOperations.RotateLeft(_h2, 15);
                _h1 += _h3;
                _h4 ^= _h1;
                _h3 = BitOperations.RotateLeft(_h3, 34);
                _h2 += _h4;
                _h5 ^= _h2;
                _h4 = BitOperations.RotateLeft(_h4, 21);

                _h3 += _h5;
                _h6 ^= _h3;
                _h5 = BitOperations.RotateLeft(_h5, 38);
                _h4 += _h6;
                _h7 ^= _h4;
                _h6 = BitOperations.RotateLeft(_h6, 33);
                _h5 += _h7;
                _h8 ^= _h5;
                _h7 = BitOperations.RotateLeft(_h7, 10);
                _h6 += _h8;
                _h9 ^= _h6;
                _h8 = BitOperations.RotateLeft(_h8, 13);

                _h7 += _h9;
                _h10 ^= _h7;
                _h9 = BitOperations.RotateLeft(_h9, 38);
                _h8 += _h10;
                _h11 ^= _h8;
                _h10 = BitOperations.RotateLeft(_h10, 53);
                _h9 += _h11;
                _h0 ^= _h9;
                _h11 = BitOperations.RotateLeft(_h11, 42);
                _h10 += _h0;
                _h1 ^= _h10;
                _h0 = BitOperations.RotateLeft(_h0, 54);
            }
        }
    }
}
