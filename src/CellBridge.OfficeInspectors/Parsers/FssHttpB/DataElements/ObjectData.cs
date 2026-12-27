#nullable disable
// Ported from OfficeDev/Office-Inspectors-for-Fiddler. See NOTICE.md in this project.
//-----------------------------------------------------------------------
// Copyright (c) 2013 Microsoft Corporation. All rights reserved.
// Use of this sample source code is subject to the terms of the Microsoft license
// agreement under which you licensed this sample source code and is provided AS-IS.
// If you did not accept the terms of the license agreement, you are not authorized
// to use this sample source code. For the terms of the license, please see the
// license agreement between you and Microsoft.
//-----------------------------------------------------------------------

namespace CellBridge.OfficeInspectors.Parsers
{
    using System;
    using System.Collections.Generic;
    using System.IO;
    using System.IO.Compression;
    using System.Xml.Serialization;
    using System.Xml;
    using System.Xml.Schema;
    using System.Reflection;
    using System.Linq;

    /// <summary>
    /// 2.2.1.12.6.4	Object Data
    /// </summary>
    public class ObjectData : BaseStructure
    {
        public StreamObjectHeader ObjectGroupObjectDataOrExcludedData;
        public ExtendedGUIDArray ObjectExtendedGUIDArray;
        public CellIDArray CellIDArray;

        public CompactUnsigned64bitInteger DataSize;
        public object Data;
        public JCID JCID;
        public ObjectSpaceObjectPropSet ObjectSpaceObjectPropSet;

        /// <summary>
        /// Parse the ObjectData structure.
        /// </summary>
        /// <param name="s">A stream containing ObjectData structure.</param>
        protected override void ParseCore(Stream s) => ReadObject(s, null);

        /// <summary>Parse the ObjectData structure for ONESTORE.</summary>
        protected override void ParseCore(Stream s, ulong partitionId) => ReadObject(s, partitionId);

        private void ReadObject(Stream s, ulong? partitionId)
        {
            ObjectGroupObjectDataOrExcludedData = new StreamObjectHeader().TryParse(s);
            int length = ObjectGroupObjectDataOrExcludedData switch
            {
                bit16StreamObjectHeaderStart header => header.Length,
                bit32StreamObjectHeaderStart header => header.GetDataLength(),
                _ => throw new InvalidDataException("Invalid Object Data header.")
            };
            if (length > s.Length - s.Position)
                throw new InvalidDataException("Object Data length exceeds the remaining payload.");
            // Constrain the reference arrays and size field too. The next
            // object's header must never complete a truncated preamble.
            using var body = new ObjectBody(s, length);
            ObjectExtendedGUIDArray = new ExtendedGUIDArray();
            ObjectExtendedGUIDArray.Parse(body);
            CellIDArray = new CellIDArray();
            CellIDArray.Parse(body);
            DataSize = new CompactUnsigned64bitInteger().TryParse(body);
            ulong size = DataSize.GetUint(DataSize);
            if (size != (ulong)(body.Length - body.Position))
                throw new InvalidDataException("Object Data size does not match the declared length.");
            if (size == 0) return;

            if (size >= 2 && ContainsStreamObjectStart16BitHeader(0x20))
            {
                var node = new IntermediateNodeObjectData();
                Data = node;
                ReadNested(s, ReadBytes(size), node);
            }
            else if (size >= 2 && ContainsStreamObjectStart16BitHeader(0x1F))
            {
                var node = new LeafNodeObjectData();
                Data = node;
                ReadNested(s, ReadBytes(size), node);
            }
            else
            {
                ReadPayload(s, ReadBytes(size), partitionId);
            }
        }

        // A non-owning window lets the basic-type readers peek and rewind
        // without allocating a second copy of the object payload.
        private sealed class ObjectBody(Stream source, int length) : Stream
        {
            private readonly long start = source.Position;
            public override bool CanRead => true;
            public override bool CanSeek => true;
            public override bool CanWrite => false;
            public override long Length => length;
            public override long Position
            {
                get => source.Position - start;
                set
                {
                    if (value < 0 || value > length) throw new EndOfStreamException();
                    source.Position = start + value;
                }
            }
            public override int ReadByte() => Position < length ? source.ReadByte() : -1;
            public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
            public override int Read(Span<byte> buffer) =>
                source.Read(buffer[..(int)Math.Min(buffer.Length, length - Position)]);
            public override long Seek(long offset, SeekOrigin origin) => Position = origin switch
            {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => checked(Position + offset),
                SeekOrigin.End => checked(length + offset),
                _ => throw new ArgumentOutOfRangeException(nameof(origin))
            };
            public override void Flush() { }
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        }

        private static void ReadNested(Stream s, byte[] bytes, BaseStructure node)
        {
            // Keep nested lengths within this object and report errors at the
            // corresponding offset in the outer response.
            using var payload = new MemoryStream(bytes, writable: false);
            try
            {
                node.Parse(payload);
                if (payload.Position != payload.Length)
                    throw new InvalidDataException("Unexpected trailing Object Data bytes.");
            }
            finally
            {
                s.Position += payload.Position - payload.Length;
            }
        }

        private void ReadPayload(Stream s, byte[] bytes, ulong? partitionId)
        {
            if (Utilities.IsEditorsTableHeader(bytes))
            {
                Data = bytes;
                Context.IsNextEditorTable = true;
            }
            else if (Utilities.IsZIPFileHeaderMatch(bytes, Utilities.LocalFileHeader) ||
                     Utilities.IsZIPFileHeaderMatch(bytes, Utilities.CentralDirectoryHeader))
            {
                // A file partition can contain just a fragment of a ZIP record.
                // Keep it opaque if decoding would require bytes from the next object.
                using var payload = new MemoryStream(bytes, writable: false);
                var zip = new ZIPFileStructure();
                try
                {
                    zip.Parse(payload);
                    Data = zip;
                }
                catch (Exception ex) when (ex is EndOfStreamException or InvalidDataException)
                {
                    Data = bytes;
                }
            }
            else if (Utilities.IsPNGHeader(bytes))
            {
                Data = bytes;
            }
            else if (Context.IsNextEditorTable)
            {
                Data = Utilities.ReadEditorsTable(bytes);
                Context.IsNextEditorTable = false;
            }
            else if (partitionId == 4)
            {
                JCID = new JCID();
                ReadNested(s, bytes, JCID);
            }
            else if (partitionId == 1)
            {
                ObjectSpaceObjectPropSet = new ObjectSpaceObjectPropSet();
                ReadNested(s, bytes, ObjectSpaceObjectPropSet);
            }
            else
            {
                Data = bytes;
            }
        }
    }
}
