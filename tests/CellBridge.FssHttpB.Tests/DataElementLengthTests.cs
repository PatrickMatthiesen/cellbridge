namespace CellBridge.FssHttpB.Tests;

public sealed class DataElementLengthTests
{
    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void MeasurementMatchesWireAcrossIdentityAndPayloadBoundaries(FsshttpbSerializationProfile profile)
    {
        foreach (uint index in new uint[] { 0, 31, 32, 1023, 1024, 131071, 131072, uint.MaxValue })
        foreach (bool nullIdentity in new[] { false, true })
        foreach (int length in new[] { -1, 0, 127, 128, 32767, 32768, 1024 * 1024 })
        {
            var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData,
                nullIdentity ? ExGuid.Null : new ExGuid(index, Guid.NewGuid()),
                nullIdentity ? SerialNumber.Null : new SerialNumber(Guid.NewGuid(), ulong.MaxValue))
            { Data = length < 0 ? null : new byte[length] };
            var writer = new BinaryWriterEx();
            element.Serialize(writer, profile);
            Assert.Equal((long)writer.Length, element.GetSerializedLength(profile));
            if (profile == FsshttpbSerializationProfile.Current)
                Assert.Equal((long)writer.Length, element.GetSerializedLength());

            // Payload length must not change the immediate metadata framing.
            var metadata = StreamObjectHeaderStart.Parse(new BinaryReaderEx(writer.ToArray()));
            element.Data = null;
            var prefix = new BinaryWriterEx();
            element.Serialize(prefix, profile);
            var emptyMetadata = StreamObjectHeaderStart.Parse(new BinaryReaderEx(prefix.ToArray()));
            Assert.Equal(emptyMetadata.Length, metadata.Length);
            Assert.Equal(emptyMetadata.HeaderSize, metadata.HeaderSize);
        }
    }

    [Fact]
    public void MeasurementRejectsUnknownProfilesLikeSerialization()
    {
        var element = new DataElement(DataElementType.None, ExGuid.Null, SerialNumber.Null);
        var profile = (FsshttpbSerializationProfile)99;
        Assert.Throws<ArgumentOutOfRangeException>(() => element.Serialize(new BinaryWriterEx(), profile));
        Assert.Throws<ArgumentOutOfRangeException>(() => element.GetSerializedLength(profile));
    }

    [Fact]
    public void MeasurementAllocationsDoNotScaleWithPayloadSize()
    {
        var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData,
            new ExGuid(1, Guid.NewGuid()), new SerialNumber(Guid.NewGuid(), 1));
        var small = new byte[1];
        var large = new byte[8 * 1024 * 1024];
        long Measure(byte[] payload)
        {
            element.Data = payload;
            for (int i = 0; i < 16; i++) element.GetSerializedLength();
            long before = GC.GetAllocatedBytesForCurrentThread();
            for (int i = 0; i < 64; i++) element.GetSerializedLength();
            return GC.GetAllocatedBytesForCurrentThread() - before;
        }
        long smallBytes = Measure(small);
        long largeBytes = Measure(large);
        Assert.InRange(largeBytes, 0, smallBytes + 16 * 1024);
        Assert.True(largeBytes < 1024 * 1024, $"Length measurement allocated {largeBytes} bytes.");
        Assert.Equal(0L, smallBytes);
        Assert.Equal(0L, largeBytes);
    }

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void PackageAndResponseSerializationAvoidPerElementTemporariesAndPreserveWire(FsshttpbSerializationProfile profile)
    {
        var package = CreatePackage(320);
        int expectedPackageLength = (profile == FsshttpbSerializationProfile.SharePoint13_11 ? 2 + 1 + 1 : 4 + 1 + 2)
            + checked((int)package.DataElements.Sum(e => e.GetSerializedLength(profile)));

        // Warm up JIT before measuring allocations on the direct-write path.
        var warmup = new BinaryWriterEx(expectedPackageLength);
        package.Serialize(warmup, profile);
        Assert.Equal(expectedPackageLength, warmup.Length);

        var directWriter = new BinaryWriterEx(expectedPackageLength);
        long before = GC.GetAllocatedBytesForCurrentThread();
        package.Serialize(directWriter, profile);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(0L, allocated);
        Assert.Equal(expectedPackageLength, directWriter.Length);

        byte[] packageWire = directWriter.ToArray();
        var decodedPackage = DataElementPackage.Deserialize(new BinaryReaderEx(packageWire));
        Assert.Equal(320, decodedPackage.DataElements.Count);
        for (int i = 0; i < 320; i++)
        {
            Assert.Equal(package.DataElements[i].DataElementExtendedGuid, decodedPackage.DataElements[i].DataElementExtendedGuid);
            Assert.Equal(package.DataElements[i].SerialNumber, decodedPackage.DataElements[i].SerialNumber);
            Assert.Equal(package.DataElements[i].DataElementType, decodedPackage.DataElements[i].DataElementType);
            Assert.Equal(package.DataElements[i].Data, decodedPackage.DataElements[i].Data);
        }

        var response = new FsshttpbResponse
        {
            DataElementPackage = package,
            SubResponses =
            {
                new FsshttpbSubResponse
                {
                    RequestId = 7,
                    RequestType = RequestTypes.QueryChanges,
                    Data = new QueryChangesSubResponseData
                    {
                        StorageIndexExtendedGuid = new ExGuid(400, Guid.Parse("11111111-2222-3333-4444-555555555555")),
                        CellKnowledgeCellGuid = Guid.Parse("66666666-7777-8888-9999-aaaaaaaaaaaa"),
                        CellKnowledgeTo = 90000,
                        Waterline = 92000,
                    },
                },
            },
        };

        var baselineWriter = new BinaryWriterEx();
        response.Serialize(baselineWriter, profile);
        byte[] expectedWire = baselineWriter.ToArray();

        byte[] serializedWire = response.ToByteArray(profile);
        Assert.Equal(expectedWire, serializedWire);
        Assert.Equal(Convert.ToBase64String(expectedWire), response.ToBase64(profile));

        // Returned buffers must be caller-owned and independent of cached DataElement arrays.
        serializedWire[0] ^= 0xFF;
        Assert.Equal(expectedWire, response.ToByteArray(profile));
        Assert.Throws<ArgumentOutOfRangeException>(() => response.ToByteArray((FsshttpbSerializationProfile)99));
        Assert.Throws<ArgumentOutOfRangeException>(() => response.ToBase64((FsshttpbSerializationProfile)99));
    }

    private static DataElementPackage CreateLargePackage()
    {
        var package = CreatePackage(32);
        package.DataElements[0].Data = [];
        foreach (int length in new[] { 127, 128, 32766, 32767, 1024 * 1024 })
        {
            var data = new byte[length];
            data[^1] = 0x7F;
            package.DataElements.Add(StorageManifestBuilder.BuildObjectDataBlobDataElement(
                new ExGuid((uint)length, Guid.NewGuid()), SerialNumber.Null, data));
        }
        return package;
    }

    [Fact]
    public void LargePutChangesUsesOneRequestBuffer()
    {
        var request = new FsshttpbCellRequest
        {
            DataElementPackage = CreateLargePackage(),
            SubRequests =
            {
                new FsshttpbCellSubRequest(RequestTypes.PutChanges)
                {
                    Data = new PutChangesSubRequestData { AuthorLogins = ["Writer"] },
                },
            },
        };
        var baseline = new BinaryWriterEx();
        request.Serialize(baseline);
        byte[] expected = baseline.ToArray();

        request.ToByteArray();
        long before = GC.GetAllocatedBytesForCurrentThread();
        byte[] wire = request.ToByteArray();
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.InRange(allocated, wire.Length, wire.Length + 16 * 1024L);
        Assert.Equal(expected, wire);
        Assert.Equal(expected, FsshttpbCellRequest.Deserialize(new BinaryReaderEx(wire)).ToByteArray());
        Assert.Equal(Convert.ToBase64String(expected), request.ToBase64());
        wire[^1] ^= 0xFF;
        Assert.Equal(expected, request.ToByteArray());
    }

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void LargePackageUsesOneResponseBuffer(FsshttpbSerializationProfile profile)
    {
        var response = new FsshttpbResponse
        {
            DataElementPackage = CreateLargePackage(),
            SubResponses =
            {
                new FsshttpbSubResponse
                {
                    RequestId = 127,
                    RequestType = RequestTypes.QueryChanges,
                    Data = new QueryChangesSubResponseData { Waterline = 32768 },
                },
                new FsshttpbSubResponse
                {
                    RequestId = 128,
                    RequestType = RequestTypes.PutChanges,
                    Status = true,
                    Error = new ResponseError(ErrorType.HResult, 0x80070005, "Read only"),
                },
            },
        };
        var baseline = new BinaryWriterEx();
        response.Serialize(baseline, profile);
        byte[] expected = baseline.ToArray();

        response.ToByteArray(profile); // Warm up before measuring allocations.
        long before = GC.GetAllocatedBytesForCurrentThread();
        byte[] wire = response.ToByteArray(profile);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.InRange(allocated, wire.Length, wire.Length + 16 * 1024L);
        Assert.Equal(expected, wire);
        Assert.Equal(expected, FsshttpbResponse.FromBytes(wire).ToByteArray(profile));
        byte[] padded = [..wire, 0xFF];
        Assert.Throws<InvalidDataException>(() => FsshttpbResponse.FromBytes(padded));

        wire[^1] ^= 0xFF;
        Assert.Equal(expected, response.ToByteArray(profile));
    }

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void CustomSubResponseReceivesTheFullWriterWithALargePackage(FsshttpbSerializationProfile profile)
    {
        var data = new LengthDependentSubResponseData();
        var response = new FsshttpbResponse
        {
            DataElementPackage = new DataElementPackage
            {
                DataElements =
                {
                    new DataElement(DataElementType.None, ExGuid.Null, SerialNumber.Null) { Data = new byte[256 * 1024] },
                },
            },
            SubResponses = { new FsshttpbSubResponse { Data = data } },
        };

        var writer = new BinaryWriterEx();
        response.Serialize(writer, profile);
        byte[] expected = writer.ToArray();
        byte[] wire = response.ToByteArray(profile);
        Assert.Equal(expected, wire);
        Assert.Equal(2, data.SerializeCalls);
        var retainedWriter = Assert.IsType<BinaryWriterEx>(data.Writer);
        Assert.Equal(expected, retainedWriter.ToArray());
        retainedWriter.WriteByte(0xFF);
        Assert.Equal(expected, wire);
    }

    private sealed class LengthDependentSubResponseData : ISubResponseData
    {
        public int SerializeCalls { get; private set; }
        public BinaryWriterEx? Writer { get; private set; }

        public void Serialize(BinaryWriterEx writer)
        {
            SerializeCalls++;
            Writer = writer;
            writer.WriteInt32(writer.Length);
        }
    }

    private static DataElementPackage CreatePackage(int count)
    {
        uint[] indices = [0, 31, 32, 1023, 1024, 131071, 131072, uint.MaxValue];
        var guid = Guid.Parse("01234567-89ab-cdef-0123-456789abcdef");
        var serialGuid = Guid.Parse("fedcba98-7654-3210-fedc-ba9876543210");
        byte[] smallBlob = StorageManifestBuilder.BuildObjectDataBlobDataElement(
            new ExGuid(1, guid), SerialNumber.Null, new byte[] { 1, 2, 3, 4, 5, 6, 7, 8 }).Data!;
        var package = new DataElementPackage();
        for (int i = 0; i < count; i++)
        {
            ExGuid id = i % 17 == 0 ? ExGuid.Null : new ExGuid(indices[i % indices.Length], guid);
            SerialNumber serial = i % 13 == 0 ? SerialNumber.Null : new SerialNumber(serialGuid, (ulong)(i + 1));
            byte[]? data = i % 5 == 0 ? null : smallBlob;
            package.DataElements.Add(new DataElement(DataElementType.ObjectDataBLOBDataElementData, id, serial)
            {
                Data = data,
            });
        }
        return package;
    }
}
