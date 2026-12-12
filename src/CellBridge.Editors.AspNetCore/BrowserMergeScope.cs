using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.WebUtilities;

namespace CellBridge.Editors.AspNetCore;

internal sealed class BrowserMergeScope : IDisposable
{
    private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);

    internal BrowserMergeScope(DocumentPackage package, string extension)
    {
        Append("CellBridge browser merge scope v1");
        Append(extension);
        Span<byte> identity = stackalloc byte[24];
        package.ResourceId.TryWriteBytes(identity);
        BinaryPrimitives.WriteInt64LittleEndian(identity[16..], package.LifecycleGeneration);
        _hash.AppendData(identity);
    }

    internal void Append(uint value)
    {
        Span<byte> bytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        _hash.AppendData(bytes);
    }

    internal void Append(string? value)
    {
        // Length prefixes distinguish adjacent fields, including missing and empty values.
        if (value is null)
        {
            Append(uint.MaxValue);
            return;
        }

        var bytes = Encoding.UTF8.GetBytes(value);
        Append((uint)bytes.Length);
        _hash.AppendData(bytes);
    }

    internal string Finish() => WebEncoders.Base64UrlEncode(_hash.GetHashAndReset());

    public void Dispose() => _hash.Dispose();
}
