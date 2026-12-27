using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using CellBridge.Client;
using CellBridge.Client.Excel;
using static CellBridge.Editors.AspNetCore.BrowserFormula;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private static string? StartCalculation(CalculationCache? cache, WorkbookCalculator calculator, string packageKey,
        List<FormulaCell>? edits, bool reuse, bool previewMatches = true)
    {
        if (cache is null || calculator.HasInvalidPreviewFormulas || edits is { Count: > 4_096 })
            return null;

        if (edits is not { Count: > 0 })
        {
            calculator.TrackCalculations(reuse ? cache.Find(packageKey) : null);
            return packageKey;
        }

        if (!previewMatches)
        {
            calculator.TrackCalculations(reuse ? cache.Find(packageKey)?.Invalidate(edits) : null);
            return null;
        }

        // Hash normalized final cell values so repeated edits can share results only within the same base package.
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        Span<byte> fields = stackalloc byte[20];
        foreach (var (sheet, address) in edits.OrderBy(static cell => cell.Sheet).ThenBy(static cell => cell.Address))
        {
            var value = calculator.GetWorksheet(sheet).Value(address);
            BinaryPrimitives.WriteUInt32LittleEndian(fields, sheet);
            BinaryPrimitives.WriteInt32LittleEndian(fields[4..], address.Row);
            BinaryPrimitives.WriteInt32LittleEndian(fields[8..], address.Column);
            BinaryPrimitives.WriteInt32LittleEndian(fields[12..], (int)value.Type);
            BinaryPrimitives.WriteInt32LittleEndian(fields[16..], value.RawValue?.Length ?? -1);
            hash.AppendData(fields);
            hash.AppendData(MemoryMarshal.AsBytes(value.RawValue.AsSpan()));
        }
        var key = packageKey + Convert.ToHexString(hash.GetHashAndReset());
        var seed = reuse ? cache.Find(key) ?? cache.Find(packageKey)?.Invalidate(edits) : null;
        calculator.TrackCalculations(seed);
        return key;
    }

    private static MemoryStream SaveCalculation(CalculationCache? cache, ExcelPackage workbook,
        WorkbookCalculator calculator, out string? key)
    {
        key = null;
        var output = workbook.SaveForEditor();
        // Transfer validated cell calculations to the exact output without retaining the package.
        if (cache is not null && calculator.Snapshot() is { } snapshot)
        {
            if (output is CompositePackageStream edit)
                key = DocumentSessionGraph.ComputeEditDigest(edit);
            else
            {
                var position = output.Position;
                output.Position = 0;
                key = Convert.ToHexString(SHA256.HashData(output));
                output.Position = position;
            }
            cache.Store(key, snapshot);
        }
        return output;
    }
}
