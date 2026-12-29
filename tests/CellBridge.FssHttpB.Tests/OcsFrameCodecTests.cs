using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed class OcsFrameCodecTests
{
    [Fact]
    public void HostVersionMatchesTheCobaltKnowledgeSerialAdvertisedToExcel()
    {
        Assert.Equal("KgnhZnsBN0y8qh354QbmegUkAAMFZABM+QgAAA==", OcsHostVersion.Encode(73513));
    }

    [Fact]
    public void BlobReferenceAndObservedFrameNameRoundTripA16ByteId()
    {
        byte[] blobId = Enumerable.Repeat((byte)0xfb, 16).ToArray();
        const string blobReference = "+/v7+/v7+/v7+/v7+/v7+w==";
        const string frameName = "{\"BlobId\":\"+/v7+/v7+/v7+/v7+/v7+w==\"}";

        Assert.Equal(blobReference, Convert.ToBase64String(blobId));
        Assert.Equal(frameName, OcsFrameCodec.BlobReferenceToFrameName(blobReference));
        Assert.Equal(blobReference, OcsFrameCodec.FrameNameToBlobReference(frameName));
    }

    [Fact]
    public void RejectsNoncanonicalBlobReferencesAndFrameNames()
    {
        Assert.Throws<FormatException>(() => OcsFrameCodec.BlobReferenceToFrameName("AQID"));
        Assert.Throws<FormatException>(() => OcsFrameCodec.BlobReferenceToFrameName(
            " AAECAwQFBgcICQoLDA0ODw=="));
        // The last four bits precede padding and must be zero.
        Assert.Throws<FormatException>(() => OcsFrameCodec.BlobReferenceToFrameName(
            "AAECAwQFBgcICQoLDA0ODx=="));
        Assert.Throws<FormatException>(() => OcsFrameCodec.FrameNameToBlobReference(
            """{"BlobId":"AAECAwQFBgcICQoLDA0ODx=="}"""));
        Assert.Throws<FormatException>(() => OcsFrameCodec.FrameNameToBlobReference(
            "{\"BlobId\":\"-_v7-_v7-_v7-_v7-_v7-w==\"}"));
        Assert.Throws<FormatException>(() => OcsFrameCodec.FrameNameToBlobReference(
            "{\"BlobId\":\"AAECAwQFBgcICQoLDA0ODw==\"}x"));
    }
}
