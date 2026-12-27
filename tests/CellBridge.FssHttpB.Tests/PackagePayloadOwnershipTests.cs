using System.Runtime.InteropServices;
using CellBridge.FssHttpB;
using CellBridge.Tests;

public sealed class PackagePayloadOwnershipTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InternalViewsBorrowTheElementWhilePublicParsersReturnDetachedBytes(bool blob)
    {
        var bytes = new byte[1024 * 1024];
        bytes[0] = 1;
        bytes[^1] = 7;
        var fixture = new GraphFixture(bytes, blob);
        var id = blob ? fixture.Blob : fixture.BaseGroup;
        var element = fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(id));

        var view = blob ? IndexedGraphRecords.ReadBlobView(element)
            : ObjectGroupDataElement.ParseOpaqueViews(element)[1].Content;
        Assert.True(MemoryMarshal.TryGetArray(view, out var segment));
        Assert.Same(element.Data, segment.Array);
        Assert.True(view.Span.SequenceEqual(bytes));

        var detached = blob ? IndexedGraphRecords.ReadBlob(element)
            : ObjectGroupDataElement.ParseOpaque(element).Objects[1].Content;
        detached[0] = 9;
        Assert.Equal(1, view.Span[0]);
        Array.Clear(element.Data!);
        Assert.Equal(7, detached[^1]);
    }
}
