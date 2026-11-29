namespace Docxodus.Internal;

/// <summary>
/// A baseline JFIF encoder (ITU T.81): YCbCr with 4:2:0 chroma, the standard quantisation tables scaled by quality
/// as libjpeg scales them, and the standard Huffman tables of Annex K. Used to display large opaque scans, which as
/// PNG make a page tens of megabytes of HTML. The WASM engine has no Skia, so this is self-contained.
/// </summary>
internal static class JpegEncoder
{
    private static readonly byte[] ZigZag =
    {
        0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20, 13, 6, 7, 14, 21, 28,
        35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59, 52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
    };

    // Annex K.1, in natural (row-major) order.
    private static readonly byte[] LuminanceQuant =
    {
        16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55, 14, 13, 16, 24, 40, 57, 69, 56, 14, 17, 22, 29, 51, 87, 80, 62,
        18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113, 92, 49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99,
    };

    private static readonly byte[] ChrominanceQuant =
    {
        17, 18, 24, 47, 99, 99, 99, 99, 18, 21, 26, 66, 99, 99, 99, 99, 24, 26, 56, 99, 99, 99, 99, 99, 47, 66, 99, 99, 99, 99, 99, 99,
        99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99,
    };

    // Annex K.3: code counts per length 1..16, then the symbols.
    private static readonly byte[] DcLuminanceCounts = { 0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0 };
    private static readonly byte[] DcLuminanceSymbols = { 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11 };
    private static readonly byte[] DcChrominanceCounts = { 0, 3, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0 };
    private static readonly byte[] DcChrominanceSymbols = { 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11 };
    private static readonly byte[] AcLuminanceCounts = { 0, 2, 1, 3, 3, 2, 4, 3, 5, 5, 4, 4, 0, 0, 1, 0x7d };
    private static readonly byte[] AcLuminanceSymbols =
    {
        0x01, 0x02, 0x03, 0x00, 0x04, 0x11, 0x05, 0x12, 0x21, 0x31, 0x41, 0x06, 0x13, 0x51, 0x61, 0x07, 0x22, 0x71, 0x14, 0x32, 0x81, 0x91, 0xa1, 0x08,
        0x23, 0x42, 0xb1, 0xc1, 0x15, 0x52, 0xd1, 0xf0, 0x24, 0x33, 0x62, 0x72, 0x82, 0x09, 0x0a, 0x16, 0x17, 0x18, 0x19, 0x1a, 0x25, 0x26, 0x27, 0x28,
        0x29, 0x2a, 0x34, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58, 0x59,
        0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69, 0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x83, 0x84, 0x85, 0x86, 0x87, 0x88, 0x89,
        0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4, 0xb5, 0xb6,
        0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3, 0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda, 0xe1, 0xe2,
        0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf1, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8, 0xf9, 0xfa,
    };
    private static readonly byte[] AcChrominanceCounts = { 0, 2, 1, 2, 4, 4, 3, 4, 7, 5, 4, 4, 0, 1, 2, 0x77 };
    private static readonly byte[] AcChrominanceSymbols =
    {
        0x00, 0x01, 0x02, 0x03, 0x11, 0x04, 0x05, 0x21, 0x31, 0x06, 0x12, 0x41, 0x51, 0x07, 0x61, 0x71, 0x13, 0x22, 0x32, 0x81, 0x08, 0x14, 0x42, 0x91,
        0xa1, 0xb1, 0xc1, 0x09, 0x23, 0x33, 0x52, 0xf0, 0x15, 0x62, 0x72, 0xd1, 0x0a, 0x16, 0x24, 0x34, 0xe1, 0x25, 0xf1, 0x17, 0x18, 0x19, 0x1a, 0x26,
        0x27, 0x28, 0x29, 0x2a, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58,
        0x59, 0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69, 0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x82, 0x83, 0x84, 0x85, 0x86, 0x87,
        0x88, 0x89, 0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4,
        0xb5, 0xb6, 0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3, 0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda,
        0xe2, 0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8, 0xf9, 0xfa,
    };

    /// <summary>cos((2x+1)uπ/16) · C(u)/2, the separable DCT basis.</summary>
    private static readonly float[] Basis = BuildBasis();

    private static float[] BuildBasis()
    {
        var basis = new float[64];
        for (int u = 0; u < 8; u++)
            for (int x = 0; x < 8; x++)
                basis[u * 8 + x] = (float)((u == 0 ? Math.Sqrt(0.5) : 1.0) / 2 * Math.Cos((2 * x + 1) * u * Math.PI / 16));
        return basis;
    }

    /// <summary>The image as baseline JPEG. <paramref name="rgba"/> is row-major RGBA; alpha is ignored.</summary>
    internal static byte[] Encode(int width, int height, byte[] rgba, int quality)
    {
        if (width <= 0 || height <= 0 || width > 65535 || height > 65535 || rgba.Length < (long)width * height * 4)
            throw new ArgumentException("Invalid image dimensions for JPEG.");
        quality = Math.Clamp(quality, 1, 100);
        int scale = quality < 50 ? 5000 / quality : 200 - quality * 2;
        var lumaQ = Scale(LuminanceQuant, scale);
        var chromaQ = Scale(ChrominanceQuant, scale);

        var output = new MemoryStream();
        void Marker(byte code) { output.WriteByte(0xFF); output.WriteByte(code); }
        void Segment(byte code, byte[] data)
        {
            Marker(code);
            output.WriteByte((byte)((data.Length + 2) >> 8)); output.WriteByte((byte)(data.Length + 2));
            output.Write(data);
        }

        Marker(0xD8); // SOI
        Segment(0xE0, new byte[] { (byte)'J', (byte)'F', (byte)'I', (byte)'F', 0, 1, 1, 0, 0, 1, 0, 1, 0, 0 }); // APP0
        var dqt = new byte[130];
        dqt[0] = 0; dqt[65] = 1;
        for (int i = 0; i < 64; i++) { dqt[1 + i] = lumaQ[ZigZag[i]]; dqt[66 + i] = chromaQ[ZigZag[i]]; }
        Segment(0xDB, dqt);
        var sof = new byte[] { 8, (byte)(height >> 8), (byte)height, (byte)(width >> 8), (byte)width, 3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1 };
        Segment(0xC0, sof); // baseline, Y sampled 2x2, Cb and Cr 1x1
        var dht = new MemoryStream();
        void Table(byte classAndId, byte[] counts, byte[] symbols) { dht.WriteByte(classAndId); dht.Write(counts); dht.Write(symbols); }
        Table(0x00, DcLuminanceCounts, DcLuminanceSymbols);
        Table(0x10, AcLuminanceCounts, AcLuminanceSymbols);
        Table(0x01, DcChrominanceCounts, DcChrominanceSymbols);
        Table(0x11, AcChrominanceCounts, AcChrominanceSymbols);
        Segment(0xC4, dht.ToArray());
        Segment(0xDA, new byte[] { 3, 1, 0x00, 2, 0x11, 3, 0x11, 0, 63, 0 }); // SOS

        var dcLuma = Codes(DcLuminanceCounts, DcLuminanceSymbols);
        var acLuma = Codes(AcLuminanceCounts, AcLuminanceSymbols);
        var dcChroma = Codes(DcChrominanceCounts, DcChrominanceSymbols);
        var acChroma = Codes(AcChrominanceCounts, AcChrominanceSymbols);
        var writer = new BitWriter(output);
        int previousY = 0, previousCb = 0, previousCr = 0;
        var block = new float[64];
        var cb = new float[64];
        var cr = new float[64];
        for (int my = 0; my < height; my += 16)
        {
            for (int mx = 0; mx < width; mx += 16)
            {
                Array.Clear(cb); Array.Clear(cr);
                for (int part = 0; part < 4; part++)
                {
                    int bx = mx + (part & 1) * 8, by = my + (part >> 1) * 8;
                    for (int y = 0; y < 8; y++)
                    {
                        int sy = Math.Min(by + y, height - 1);
                        for (int x = 0; x < 8; x++)
                        {
                            int sx = Math.Min(bx + x, width - 1), at = (sy * width + sx) * 4;
                            float r = rgba[at], g = rgba[at + 1], b = rgba[at + 2];
                            block[y * 8 + x] = 0.299f * r + 0.587f * g + 0.114f * b - 128f;
                            int c = ((part >> 1) * 4 + y / 2) * 8 + (part & 1) * 4 + x / 2;
                            cb[c] += (-0.168736f * r - 0.331264f * g + 0.5f * b) / 4f;
                            cr[c] += (0.5f * r - 0.418688f * g - 0.081312f * b) / 4f;
                        }
                    }
                    previousY = EncodeBlock(writer, block, lumaQ, previousY, dcLuma, acLuma);
                }
                previousCb = EncodeBlock(writer, cb, chromaQ, previousCb, dcChroma, acChroma);
                previousCr = EncodeBlock(writer, cr, chromaQ, previousCr, dcChroma, acChroma);
            }
        }
        writer.Flush();
        Marker(0xD9); // EOI
        return output.ToArray();
    }

    private static byte[] Scale(byte[] table, int scale)
    {
        var scaled = new byte[64];
        for (int i = 0; i < 64; i++) scaled[i] = (byte)Math.Clamp((table[i] * scale + 50) / 100, 1, 255);
        return scaled;
    }

    /// <summary>The (code, length) of every symbol, from a table's per-length counts (Annex C).</summary>
    private static (ushort Code, byte Length)[] Codes(byte[] counts, byte[] symbols)
    {
        var codes = new (ushort, byte)[256];
        int code = 0, k = 0;
        for (int length = 1; length <= 16; length++)
        {
            for (int i = 0; i < counts[length - 1]; i++) codes[symbols[k++]] = ((ushort)code++, (byte)length);
            code <<= 1;
        }
        return codes;
    }

    private static int EncodeBlock(BitWriter writer, float[] samples, byte[] quant, int previousDc,
        (ushort Code, byte Length)[] dc, (ushort Code, byte Length)[] ac)
    {
        Span<float> rows = stackalloc float[64];
        for (int y = 0; y < 8; y++)
            for (int u = 0; u < 8; u++)
            {
                float sum = 0;
                for (int x = 0; x < 8; x++) sum += samples[y * 8 + x] * Basis[u * 8 + x];
                rows[y * 8 + u] = sum;
            }
        Span<int> coefficients = stackalloc int[64];
        for (int v = 0; v < 8; v++)
            for (int u = 0; u < 8; u++)
            {
                float sum = 0;
                for (int y = 0; y < 8; y++) sum += rows[y * 8 + u] * Basis[v * 8 + y];
                coefficients[v * 8 + u] = (int)MathF.Round(sum / quant[v * 8 + u]);
            }

        int value = coefficients[0], difference = value - previousDc;
        int size = Magnitude(difference);
        writer.Write(dc[size].Code, dc[size].Length);
        if (size > 0) writer.Write(Bits(difference, size), size);
        int zeros = 0;
        for (int i = 1; i < 64; i++)
        {
            int coefficient = coefficients[ZigZag[i]];
            if (coefficient == 0) { zeros++; continue; }
            while (zeros > 15) { writer.Write(ac[0xF0].Code, ac[0xF0].Length); zeros -= 16; }
            size = Magnitude(coefficient);
            int symbol = (zeros << 4) | size;
            writer.Write(ac[symbol].Code, ac[symbol].Length);
            writer.Write(Bits(coefficient, size), size);
            zeros = 0;
        }
        if (zeros > 0) writer.Write(ac[0x00].Code, ac[0x00].Length); // EOB
        return value;
    }

    private static int Magnitude(int value)
    {
        value = Math.Abs(value);
        int size = 0;
        while (value > 0) { size++; value >>= 1; }
        return size;
    }

    /// <summary>A coefficient's additional bits: the value itself, or for a negative one its one's complement.</summary>
    private static int Bits(int value, int size) => value >= 0 ? value : value + (1 << size) - 1;

    private sealed class BitWriter(Stream output)
    {
        private int buffer, count;

        internal void Write(int bits, int length)
        {
            for (int i = length - 1; i >= 0; i--)
            {
                buffer = (buffer << 1) | ((bits >> i) & 1);
                if (++count == 8) Emit();
            }
        }

        private void Emit()
        {
            output.WriteByte((byte)buffer);
            if (buffer == 0xFF) output.WriteByte(0); // byte stuffing
            buffer = 0; count = 0;
        }

        internal void Flush()
        {
            if (count == 0) return;
            buffer = (buffer << (8 - count)) | ((1 << (8 - count)) - 1); // pad with ones
            count = 8;
            Emit();
        }
    }
}
