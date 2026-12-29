using System.Text;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryWriter
{
    private const int MaxFontTableBytes = 64 * 1024;
    private const int FfnPanoseLength = 10;
    private const int FfnSignatureLength = 24;
    private const int FfnFixedLength = 5 + FfnPanoseLength + FfnSignatureLength;
    private const int FfnMaxNameLength = (byte.MaxValue - FfnFixedLength) / 2 - 1;

    private sealed class FontCatalog
    {
        private readonly Dictionary<string, int> _indexes = new(StringComparer.Ordinal);
        private readonly List<string> _faces = [];

        internal FontCatalog(string defaultFace)
        {
            RegisterFace(defaultFace, used: true);
        }

        internal int ByteLength { get; private set; } = 4; // SttbfFfn header.

        internal int GetIndex(string name) => _indexes[name];

        internal void Register(OcsWordFonts? fonts, bool used)
        {
            if (fonts is null)
                return;
            if (fonts.Hint is not (OcsWordFontHint.Default or OcsWordFontHint.EastAsia or OcsWordFontHint.ComplexScript))
                throw new InvalidDataException("Unsupported Word font hint.");

            if (fonts.Ascii is { } ascii)
                RegisterFace(ascii, used);
            if (fonts.EastAsia is { } eastAsia)
                RegisterFace(eastAsia, used);
            if (fonts.HighAnsi is { } highAnsi)
                RegisterFace(highAnsi, used);
            if (fonts.ComplexScript is { } complexScript)
                RegisterFace(complexScript, used);
        }

        private void RegisterFace(string name, bool used)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Length > FfnMaxNameLength)
                throw new InvalidDataException("A Word font name is empty or too long for an FFN record.");
            if (_indexes.ContainsKey(name))
                return;

            foreach (var character in name)
            {
                if (char.IsControl(character) || character is '\uFFFE' or '\uFFFF')
                    throw new InvalidDataException("A Word font name contains an unsupported character.");
            }
            try
            {
                _ = Utf16.GetByteCount(name);
            }
            catch (EncoderFallbackException exception)
            {
                throw new InvalidDataException("A Word font name contains invalid UTF-16.", exception);
            }

            if (!used)
                return;
            var recordLength = 1 + FontRecordLength(name); // Include cchData.
            if (recordLength > MaxFontTableBytes - ByteLength)
                throw new InvalidDataException("The generated Word font table exceeds the supported size.");
            _indexes.Add(name, _faces.Count);
            _faces.Add(name);
            ByteLength += recordLength;
        }

        internal void Write(BinaryWriter writer, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            writer.Write((ushort)_faces.Count); // SttbfFfn.cData
            writer.Write((ushort)0); // cbExtra
            foreach (var name in _faces)
            {
                ct.ThrowIfCancellationRequested();
                writer.Write((byte)FontRecordLength(name));
                writer.Write((byte)0); // FFID: default pitch and unspecified family.
                writer.Write((ushort)400); // Regular weight.
                writer.Write((byte)1); // DEFAULT_CHARSET
                writer.Write((byte)0); // No alternate font name.
                // The model supplies the face name. Its installed font metadata is unavailable.
                WriteZeros(writer.BaseStream, FfnPanoseLength + FfnSignatureLength);
                writer.Write(name.AsSpan());
                writer.Write((ushort)0);
            }
        }
    }

    private static int FontRecordLength(string name) => FfnFixedLength + 2 * (name.Length + 1);
}
