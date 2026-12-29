namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    private static void ValidateDrawingShell(Stream table, Extent extent)
    {
        if (extent.Length == 0)
            return;
        if (extent.Length > PageSize)
            throw Invalid("unsupported OfficeArt drawing data");
        Span<byte> bytes = stackalloc byte[extent.Length];
        ReadAt(table, extent.Start, bytes, extent.End);

        // OfficeArtContent can exist even in a text-only document. Admit the
        // drawing group metadata and at most one main-story drawing.
        ReadOnlySpan<byte> content = bytes;
        var defaults = ReadArtRecord(ref content, 0xF000, 15, out _);
        var groupInfo = ReadArtRecord(ref defaults, 0xF006, 0, out _); // OfficeArtFDGGBlock
        if (groupInfo.Length < 16 || (groupInfo.Length - 16) % 8 != 0 ||
            U32(groupInfo, 4) != (groupInfo.Length - 16) / 8 + 1)
            throw Invalid("invalid OfficeArt drawing group information");
        if (defaults.Length >= 8 && U16(defaults, 2) == 0xF00B)
            _ = ReadArtRecord(ref defaults, 0xF00B, 3, out _); // Default shape options
        if (defaults.Length >= 8 && U16(defaults, 2) == 0xF11E)
            _ = ReadArtRecord(ref defaults, 0xF11E, 0, out _); // Recent colors
        if (!defaults.IsEmpty)
            throw Invalid("unsupported OfficeArt drawing group");
        if (content.IsEmpty)
            return;
        if (content[0] != 0)
            throw Invalid("unsupported OfficeArt drawing story");
        content = content[1..];

        var drawing = ReadArtRecord(ref content, 0xF002, 15, out _);
        var info = ReadArtRecord(ref drawing, 0xF008, 0, out _); // OfficeArtFDG
        var group = ReadArtRecord(ref drawing, 0xF003, 15, out _);
        var root = ReadArtRecord(ref group, 0xF004, 15, out _);
        var coordinates = ReadArtRecord(ref root, 0xF009, 1, out _);
        var rootShape = ReadArtRecord(ref root, 0xF00A, 2, out _);
        // The root group only establishes the drawing coordinate system.
        if (!content.IsEmpty || !group.IsEmpty || !root.IsEmpty || info.Length != 8 ||
            coordinates.Length != 16 || rootShape.Length != 8 || (U32(rootShape, 4) & 0xFFF) != 0x005)
            throw Invalid("unsupported OfficeArt shape group");

        if (!drawing.IsEmpty)
        {
            var background = ReadArtRecord(ref drawing, 0xF004, 15, out _);
            ValidateInvisibleBackground(background);
            if (!drawing.IsEmpty)
                throw Invalid("unsupported OfficeArt drawing shapes");
        }
    }

    private static void ValidateInvisibleBackground(ReadOnlySpan<byte> background)
    {
        var shape = ReadArtRecord(ref background, 0xF00A, 2, out int shapeType);
        // Word writes a background rectangle even when the page has no fill.
        if (shape.Length != 8 || shapeType != 1 || (U32(shape, 4) & 0xDFF) != 0xC00)
            throw Invalid("unsupported OfficeArt background shape");
        var options = ReadArtRecord(ref background, 0xF00B, 3, out int count);
        if (options.Length != count * 6)
            throw Invalid("unsupported complex OfficeArt background properties");
        bool noFill = false;
        bool noLine = false;
        int previous = 0;
        for (int i = 0; i < options.Length; i += 6)
        {
            int property = U16(options, i);
            uint value = U32(options, i + 2);
            if (property <= previous)
                throw Invalid("unsorted OfficeArt background properties");
            switch (property)
            {
                case 0x01BF when value == 0x00100000: // Use fFilled, with fFilled clear.
                    noFill = true;
                    break;
                case 0x01FF when value == 0x00080000: // Use fLine, with fLine clear.
                    noLine = true;
                    break;
                case 0x01CB when value == 0: // No line width
                case 0x0304 when value == 9: // Hide in monochrome mode
                case 0x033F when value == 0x00010001: // Background shape flag
                    break;
                default:
                    throw Invalid($"unsupported OfficeArt background property 0x{property:X4}");
            }
            previous = property;
        }
        if (!background.IsEmpty)
        {
            var clientData = ReadArtRecord(ref background, 0xF011, 0, out _);
            if (clientData.Length != 4 || U32(clientData, 0) != 1)
                throw Invalid("unsupported OfficeArt background client data");
        }
        if (!noFill || !noLine || !background.IsEmpty)
            throw Invalid("painted or unsupported OfficeArt background");
    }

    private static ReadOnlySpan<byte> ReadArtRecord(ref ReadOnlySpan<byte> source, ushort type,
        int version, out int instance)
    {
        if (source.Length < 8 || U16(source, 2) != type || (U16(source, 0) & 15) != version)
            throw Invalid($"missing or invalid OfficeArt record 0x{type:X4}");
        uint length = U32(source, 4);
        if (length > source.Length - 8)
            throw Invalid("truncated OfficeArt record");
        instance = U16(source, 0) >> 4;
        var data = source.Slice(8, (int)length);
        source = source[(8 + (int)length)..];
        return data;
    }
}
