#nullable disable
// Ported from OfficeDev/Office-Inspectors-for-Fiddler. See NOTICE.md in this project.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;


namespace CellBridge.OfficeInspectors.Parsers
{
    public abstract class BaseStructure
    {
        // A node borrows its input only while decoding. Restore the previous input
        // on every exit, including failures and nested parsing on the same node.
        private Stream stream;
        internal InspectionContext Context => InspectionContext.For(stream);

        private protected readonly ref struct ParseScope(BaseStructure owner, Stream previous)
        {
            public void Dispose() => owner.stream = previous;
        }

        private protected ParseScope BeginParse(Stream s)
        {
            ArgumentNullException.ThrowIfNull(s);
            if (!s.CanRead || !s.CanSeek)
                throw new ArgumentException("Inspection requires a readable, seekable stream.", nameof(s));
            var scope = new ParseScope(this, stream);
            stream = s;
            return scope;
        }

        public void Parse(Stream s)
        {
            using var input = BeginParse(s);
            ParseCore(s);
        }

        public void Parse(Stream s, ulong partitionId)
        {
            using var input = BeginParse(s);
            ParseCore(s, partitionId);
        }

        public void Parse(Stream s, bool is2ndParse)
        {
            using var input = BeginParse(s);
            ParseCore(s, is2ndParse);
        }

        protected virtual void ParseCore(Stream s) => throw new NotSupportedException();
        protected virtual void ParseCore(Stream s, ulong partitionId) => throw new NotSupportedException();
        protected virtual void ParseCore(Stream s, bool is2ndParse) => throw new NotSupportedException();

        /// <summary>
        /// Override the ToString method to return empty.
        /// </summary>
        /// <returns>Empty string value</returns>
        public override string ToString()
        {
            return "";
        }

        public byte GetBits(byte b, int index, int length) =>
            (byte)ExtractBits(b, index, length, 8);

        public ushort GetBits(short b, int index, int length) =>
            (ushort)ExtractBits(unchecked((ushort)b), index, length, 16);

        public uint GetBits(int b, int index, int length) =>
            (uint)ExtractBits(unchecked((uint)b), index, length, 32);

        public ulong GetBits(long b, int index, int length) =>
            ExtractBits(unchecked((ulong)b), index, length, 64);

        private static ulong ExtractBits(ulong value, int index, int length, int width)
        {
            if ((uint)index >= width)
                throw new ArgumentOutOfRangeException(nameof(index));
            if ((uint)length > width - index)
                throw new ArgumentOutOfRangeException(nameof(length));
            // C# masks the shift count, so shifting a ulong by 64 would shift by zero.
            return length == 64 ? value : (value >> index) & ((1UL << length) - 1);
        }

        /// <summary>
        /// Read an Int16 value from stream
        /// </summary>
        /// <returns>An Int16 value</returns>
        protected Int16 ReadINT16()
        {
            int value;
            int b1, b2;
            b1 = ReadByte();
            b2 = ReadByte();

            value = (b2 << 8) | b1;

            return (Int16)value;
        }

        /// <summary>
        /// Read an Int32 value from stream
        /// </summary>
        /// <returns>An Int32 value</returns>
        protected Int32 ReadINT32()
        {
            long value;
            int b1, b2, b3, b4;
            b1 = ReadByte();
            b2 = ReadByte();
            b3 = ReadByte();
            b4 = ReadByte();

            value = (b4 << 24) | (b3 << 16) | (b2 << 8) | b1;

            return (Int32)value;
        }

        /// <summary>
        /// Read an long value from stream
        /// </summary>
        /// <returns>An long value</returns>
        public long ReadINT64()
        {
            long low = (uint)this.ReadINT32();
            long high = this.ReadINT32();

            // 0x100000000 is 2 raised to the 32th power plus 1
            return (long)((high << 32) | low);
        }

        /// <summary>
        /// Read an Boolean value from stream
        /// </summary>
        /// <returns>An Boolean value</returns>
        protected Boolean ReadBoolean()
        {
            return ReadByte() != 0x00;
        }

        /// <summary>
        /// Read a byte value from stream
        /// </summary>
        /// <returns>A byte</returns>
        protected byte ReadByte()
        {
            int value = stream.ReadByte();
            if (value == -1)
            {
                throw new EndOfStreamException("Incomplete inspector payload.");
            }
            return (byte)value;
        }

        /// <summary>
        /// Read a GUID value from stream
        /// </summary>
        /// <returns>A GUID value</returns>
        protected Guid ReadGuid()
        {
            if (stream.Length - stream.Position < 16)
                throw new InvalidDataException("GUID exceeds the remaining inspector payload.");
            Span<byte> bytes = stackalloc byte[16];
            stream.ReadExactly(bytes);
            return new Guid(bytes);
        }

        /// <summary>
        /// Read an ushort value from stream
        /// </summary>
        /// <returns>An ushort value</returns>
        protected ushort ReadUshort()
        {
            int value;
            int b1, b2;
            b1 = ReadByte();
            b2 = ReadByte();

            value = (b2 << 8) | b1;

            return (ushort)value;
        }

        /// <summary>
        /// Read an uint value from stream
        /// </summary>
        /// <returns>An uint value</returns>
        protected uint ReadUint()
        {
            long value;
            int b1, b2, b3, b4;
            b1 = ReadByte();
            b2 = ReadByte();
            b3 = ReadByte();
            b4 = ReadByte();

            value = (b4 << 24) | (b3 << 16) | (b2 << 8) | b1;

            return (uint)value;
        }

        /// <summary>
        /// Read an uLong value from stream
        /// </summary>
        /// <returns>An uLong value</returns>
        protected ulong ReadUlong()
        {
            long low = (uint)this.ReadUint();
            long high = (uint)this.ReadUint();

            return (ulong)(high << 32 | low);
        }

        /// <summary>
        /// Read an three bytes value as uint from stream
        /// </summary>
        /// <returns>An int value</returns>
        protected int Read3Bytes()
        {
            long value;
            int b1, b2, b3;
            b1 = ReadByte();
            b2 = ReadByte();
            b3 = ReadByte();

            value = (b3 << 16) | (b2 << 8) | b1;

            return (int)value;
        }

        /// <summary>
        /// Read an five bytes value as ulong from stream
        /// </summary>
        /// <returns>An long value</returns>
        protected long Read5Bytes() => ReadUint() | ((long)ReadByte() << 32);

        /// <summary>
        /// Read an six bytes value as ulong from stream
        /// </summary>
        /// <returns>An Long value</returns>
        protected long Read6Bytes()
        {
            long low = (int)this.Read3Bytes();
            long high = (int)this.Read3Bytes();

            return high << 24 | low;
        }

        /// <summary>
        /// Read an seven bytes value as ulong from stream
        /// </summary>
        /// <returns>An Long value</returns>
        protected long Read7Bytes() => ReadUint() | ((long)Read3Bytes() << 32);

        /// <summary>
        /// Read string value from stream according to string terminator and Encoding method
        /// </summary>
        /// <param name="encoding">The character Encoding</param>
        /// <param name="terminator">The string terminator</param>
        /// <param name="length">The string length.</param>
        /// <param name="reducedUnicode">True means reduced Unicode character string. The terminating null character is one zero byte.</param>
        /// <returns>A string value</returns>
        protected string ReadString(Encoding encoding, string terminator = "\0", int stringlength = 0, bool reducedUnicode = false)
        {
            if (stringlength < 0)
                throw new InvalidDataException("Negative inspector string length.");
            if (stringlength == 0 && terminator.Length == 0)
                return string.Empty;
            string result = null;
            StringBuilder value = new StringBuilder();
            if (stringlength == 0)
            {
                int length = terminator.Length;
                bool terminated = false;
                // Read Null-terminated reduced Unicode character string. The terminating null character is one zero byte.
                if ((encoding == Encoding.Unicode) && (reducedUnicode))
                {
                    while (!terminated)
                    {
                        byte[] tempbytes = new byte[2];
                        tempbytes[0] = ReadByte();
                        if (Encoding.ASCII.GetChars(tempbytes, 0, 1)[0].ToString() == "\0")
                        {
                            terminated = true;
                            break;
                        }
                        tempbytes[1] = ReadByte();
                        char[] chars = Encoding.Unicode.GetChars(tempbytes, 0, 2);
                        value.Append(chars);
                    }
                    result = value.ToString();
                }
                else
                {
                    while (!terminated)
                    {
                        value.Append(ReadChar(encoding));
                        if (value.Length < length)
                        {
                            continue;
                        }
                        int i;
                        for (i = length - 1; i >= 0; i--)
                        {
                            if (terminator[i] != value[value.Length - length + i])
                            {
                                break;
                            }
                        }
                        terminated = i < 0;
                    }
                    result = value.Remove(value.Length - length, length).ToString();
                }
            }
            else
            {
                int size = stringlength;
                while (size != 0)
                {
                    value.Append(ReadChar(encoding));
                    size--;
                }
                result = value.ToString();
            }
            return result;
        }

        /// <summary>
        /// Read bytes from stream
        /// </summary>
        /// <param name="length">The byte length to read</param>
        /// <returns>Bytes value</returns>
        protected byte[] ReadBytes(ulong length)
        {
            if (length > int.MaxValue)
                throw new InvalidDataException("Byte length exceeds the inspector limit.");
            return ReadBytes((int)length);
        }

        protected byte[] ReadBytes(int length)
        {
            if ((uint)length > Array.MaxLength || length > stream.Length - stream.Position)
                throw new InvalidDataException("Byte length exceeds the remaining inspector payload.");
            byte[] bytes = new byte[length];
            stream.ReadExactly(bytes);
            return bytes;
        }

        /// <summary>
        /// Read character from stream
        /// </summary>
        /// <param name="encoding">The text encoding</param>
        /// <returns>A char value</returns>
        protected char ReadChar(Encoding encoding)
        {
            // Decode incrementally so short reads and truncated multibyte
            // characters cannot consume bytes belonging to the next field.
            var decoder = encoding.GetDecoder();
            Span<byte> next = stackalloc byte[1];
            Span<char> chars = stackalloc char[2];
            while (true)
            {
                next[0] = ReadByte();
                int count = decoder.GetChars(next, chars, flush: false);
                if (count == 1) return chars[0];
                if (count > 1)
                    throw new InvalidDataException("Expected a single UTF-16 code unit.");
            }
        }

        /// <summary>
        /// Get the current byte of stream
        /// </summary>
        /// <returns>the current byte of stream</returns>
        protected byte CurrentByte()
        {
            byte current = this.ReadByte();
            stream.Position -= 1;

            return current;
        }

        /// <summary>
        /// Get the next four bytes of stream
        /// </summary>
        /// <returns>the next four bytes of stream</returns>
        protected byte[] NextFourBytes()
        {
            if (stream.Length - stream.Position < 4) return [];
            byte[] fourBytes = this.ReadBytes(4);
            stream.Position -= 4;

            return fourBytes;
        }

        #region Helper for FSHHTPB
        /// <summary>
        /// specify whether stream contains Stream Object Header
        /// </summary>
        /// <param name="headerType">a ushort indicate the type of the stream object header</param>
        /// <returns>bool value indicates whether the stream contains Stream object header in current postion</returns>
        public bool ContainsStreamObjectHeader(ushort headerType)
        {
            byte lsb = ReadByte();
            stream.Position -= 1;

            // StreamObjectStart16BitHeader
            if ((lsb & 0x03) == 0x0)
            {
                long header16BitValue = GetBigEnidan(2);
                return (header16BitValue >> 3 & 0x3F) == headerType;
            }

            // StreamObjectStart32BitHeader
            if ((lsb & 0x03) == 0x2)
            {
                long header32BitValue = GetBigEnidan(3);
                return (header32BitValue >> 3 & 0x3FFF) == headerType;
            }
            return false;
        }

        /// <summary>
        /// specify whether stream contains Stream Object Start 16Bit Header
        /// </summary>
        /// <param name="headerType">a ushort indicate the type of the 16 bit stream object header</param>
        /// <returns>bool value indicates whether the stream contains a 16bit Stream object header in current postion</returns>
        public bool ContainsStreamObjectStart16BitHeader(ushort headerType)
        {
            byte lsb = ReadByte();
            stream.Position -= 1;
            if ((lsb & 0x03) == 0x0)
            {
                long header16BitValue = GetBigEnidan(2);
                return (header16BitValue >> 3 & 0x3F) == headerType;
            }
            return false;
        }

        /// <summary>
        /// specify whether stream contains Stream Object Start 32Bit Header
        /// </summary>
        /// <param name="headerType">a ushort indicate the type of the 32 bit stream object header</param>
        /// <returns>bool value indicates whether the stream contains a 32bit Stream object header in current postion</returns>
        public bool ContainsStreamObjectStart32BitHeader(ushort headerType)
        {
            byte lsb = ReadByte();
            stream.Position -= 1;
            // StreamObjectStart32BitHeader
            if ((lsb & 0x03) == 0x2)
            {
                long header32BitValue = GetBigEnidan(3);
                return (header32BitValue >> 3 & 0x3FFF) == headerType;
            }

            return false;
        }

        /// <summary>
        /// read bytes from stream to long in big enidan.
        /// </summary>
        /// <param name="byteNumber">byte number need to read</param>
        /// <returns>the big endian int value</returns>
        public long GetBigEnidan(int byteNumber)
        {
            long result = 0x0;

            for (int i = 0; i < byteNumber; i++)
            {
                long byteOfi = ReadByte();
                result = result | (byteOfi << 8 * i);
            }
            stream.Position -= byteNumber;
            return result;
        }

        /// <summary>
        /// Get the length of the ExtenedGUID
        /// </summary>
        /// <param name="byteOffset">the offset from the current position of the stream</param>
        /// <returns>the size of the ExtendedGUID in bytes</returns>
        public int GetExtendedGUIDBytesLen(int byteOffset)
        {
            stream.Position = stream.Position + byteOffset;
            byte lsb = ReadByte();
            stream.Position -= (byteOffset + 1);
            if (lsb == 0x0)
                return 1;

            if (lsb == 0x80)
                return 21;

            if ((lsb & 0x07) == 0x4)
                return 17;

            if ((lsb & 0x3F) == 0x20)
                return 18;

            if ((lsb & 0x7F) == 0x40)
                return 19;

            return 0;
        }

        /// <summary>
        /// Get the length of the SerialNumber
        /// </summary>
        /// <param name="byteOffset">the offset from the current position of the stream</param>
        /// <returns>the size of the SerialNumber in bytes</returns>
        public int GetSerialNumberBytesLen(int byteOffset)
        {
            stream.Position = stream.Position + byteOffset;
            byte lsb = ReadByte();
            stream.Position -= (byteOffset + 1);
            if (lsb == 0x0)
                return 1;

            if (lsb == 0x80)
                return 25;

            return 0;
        }

        /// <summary>
        /// Read CompactUnsigned64bitInteger from stream
        /// </summary>
        /// <param name="byteOffset">the offset from the current position of the stream</param>
        /// <returns></returns>
        public long ReadCompactUnsigned64bitIntegerValue(int byteOffset)
        {
            long position = stream.Position;
            try
            {
                stream.Position = checked(position + byteOffset);
                var value = new CompactUnsigned64bitInteger().TryParse(stream);
                return unchecked((long)value.GetUint(value));
            }
            finally
            {
                stream.Position = position;
            }
        }

        /// <summary>
        /// Get DataElementPackage Type
        /// </summary>
        /// <returns>DataElementPackage type</returns>
        public long PreReadDataElementPackageType()
        {
            if (!ContainsStreamObjectHeader(0x01)) return -1;
            long position = stream.Position;
            try
            {
                new StreamObjectHeader().TryParse(stream);
                new ExtendedGUID().TryParse(stream);
                new SerialNumber().TryParse(stream);
                var type = new CompactUnsigned64bitInteger().TryParse(stream);
                return checked((long)type.GetUint(type));
            }
            finally
            {
                stream.Position = position;
            }
        }

        internal bool ContainsStreamObjectEndHeader(ushort headerType)
        {
            long position = stream.Position;
            try
            {
                int first = ReadByte();
                int discriminator = first & 3;
                if (discriminator is not (1 or 3)) return false;
                int value = discriminator == 3 ? first | (ReadByte() << 8) : first;
                return value >> 2 == headerType;
            }
            finally
            {
                stream.Position = position;
            }
        }
        #endregion
    }
}
