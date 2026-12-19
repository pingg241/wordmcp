using System.Buffers.Binary;

namespace WordMcp.OpenXml;

/// <summary>从文件头读出常见位图的像素尺寸和分辨率，用来算插入时的自然大小。读不出的格式交给 Word 的 AddPicture。</summary>
internal sealed record ImageInfo(string Extension, string ContentType, int Width, int Height, double DpiX, double DpiY)
{
    /// <summary>按 96 dpi（或文件里记录的分辨率）换算的宽度，单位磅。</summary>
    public double WidthPoints => Width * 72 / DpiX;

    public double HeightPoints => Height * 72 / DpiY;

    public static ImageInfo? Read(byte[] data)
    {
        try
        {
            if (data.Length > 24 && data[0] == 0x89 && data[1] == 'P' && data[2] == 'N' && data[3] == 'G')
            {
                return Png(data);
            }

            if (data.Length > 4 && data[0] == 0xFF && data[1] == 0xD8)
            {
                return Jpeg(data);
            }

            if (data.Length > 10 && data[0] == 'G' && data[1] == 'I' && data[2] == 'F')
            {
                return new ImageInfo("gif", "image/gif", BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(6)),
                    BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(8)), 96, 96);
            }

            if (data.Length > 26 && data[0] == 'B' && data[1] == 'M')
            {
                return new ImageInfo("bmp", "image/bmp", BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(18)),
                    Math.Abs(BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(22))), 96, 96);
            }
        }
        catch (ArgumentOutOfRangeException)
        {
        }

        return null;
    }

    private static ImageInfo Png(byte[] data)
    {
        var width = BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(16));
        var height = BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(20));
        double dpiX = 96, dpiY = 96;
        var offset = 8;
        while (offset + 12 <= data.Length)
        {
            var length = BinaryPrimitives.ReadInt32BigEndian(data.AsSpan(offset));
            var type = System.Text.Encoding.ASCII.GetString(data, offset + 4, 4);
            if (type == "pHYs" && length >= 9 && data[offset + 16] == 1)
            {
                // 单位是每米像素
                var x = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(offset + 8));
                var y = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(offset + 12));
                if (x > 0 && y > 0)
                {
                    dpiX = Math.Round(x * 0.0254);
                    dpiY = Math.Round(y * 0.0254);
                }
            }

            if (type is "IDAT" or "IEND" || length < 0)
            {
                break;
            }

            offset += 12 + length;
        }

        return new ImageInfo("png", "image/png", width, height, dpiX, dpiY);
    }

    private static ImageInfo? Jpeg(byte[] data)
    {
        double dpiX = 96, dpiY = 96;
        var offset = 2;
        while (offset + 9 < data.Length)
        {
            if (data[offset] != 0xFF)
            {
                offset++;
                continue;
            }

            var marker = data[offset + 1];
            var length = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 2));
            if (marker == 0xE0 && length >= 14 && data[offset + 4] == 'J' && data[offset + 5] == 'F')
            {
                var units = data[offset + 11];
                var x = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 12));
                var y = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 14));
                if (x > 1 && y > 1 && units is 1 or 2)
                {
                    dpiX = units == 1 ? x : x * 2.54;
                    dpiY = units == 1 ? y : y * 2.54;
                }
            }

            // SOF0–SOF15（除去 DHT、JPG、DAC）带有图像尺寸
            if (marker is >= 0xC0 and <= 0xCF && marker is not (0xC4 or 0xC8 or 0xCC))
            {
                var height = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 5));
                var width = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(offset + 7));
                return new ImageInfo("jpeg", "image/jpeg", width, height, dpiX, dpiY);
            }

            offset += 2 + length;
        }

        return null;
    }
}
