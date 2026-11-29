using System;
using Docxodus.Internal;
using SkiaSharp;
using Xunit;

namespace Docxodus.Tests;

public class JpegEncoderTests
{
    // A smooth colour gradient whose size is not a multiple of the 16-pixel block, so edge blocks repeat
    // their last row and column. At quality 90 every decoded pixel lies close to its source.
    [Theory]
    [InlineData(37, 21)]
    [InlineData(16, 16)]
    [InlineData(1, 1)]
    public void ABaselineJpegDecodesToTheSourcePixels(int width, int height)
    {
        var rgba = new byte[width * height * 4];
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                int at = (y * width + x) * 4;
                rgba[at] = (byte)(40 + x * 150 / Math.Max(1, width - 1));
                rgba[at + 1] = (byte)(200 - y * 120 / Math.Max(1, height - 1));
                rgba[at + 2] = 128;
                rgba[at + 3] = 255;
            }

        var jpeg = JpegEncoder.Encode(width, height, rgba, 90);
        Assert.Equal(new byte[] { 0xFF, 0xD8 }, jpeg[..2]);
        Assert.Equal(new byte[] { 0xFF, 0xD9 }, jpeg[^2..]);
        using var bitmap = SKBitmap.Decode(jpeg);
        Assert.NotNull(bitmap);
        Assert.Equal(width, bitmap.Width);
        Assert.Equal(height, bitmap.Height);
        int worst = 0;
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                var pixel = bitmap.GetPixel(x, y);
                int at = (y * width + x) * 4;
                worst = Math.Max(worst, Math.Max(Math.Abs(pixel.Red - rgba[at]),
                    Math.Max(Math.Abs(pixel.Green - rgba[at + 1]), Math.Abs(pixel.Blue - rgba[at + 2]))));
            }
        Assert.True(worst <= 10, $"largest channel difference {worst}");
    }
}
