using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Read;

/// <summary>Creation ids for objects that carry none: derived from where they are, so every read gives the same.</summary>
internal static class StableIds
{
    private const ulong Offset = 0xcbf29ce484222325;
    private const ulong Prime = 0x100000001b3;

    /// <summary>A UUID (version 8) from a seed; the same algorithm as @artiwright/model stableCreationId.</summary>
    public static string From(string seed)
    {
        var hex = (Fnv($"a:{seed}").ToString("x16", CultureInfo.InvariantCulture) + Fnv($"b:{seed}").ToString("x16", CultureInfo.InvariantCulture)).ToCharArray();
        hex[12] = '8';
        hex[16] = ((Convert.ToInt32(hex[16].ToString(), 16) & 0x3) | 0x8).ToString("x", CultureInfo.InvariantCulture)[0];
        var h = new string(hex);
        return $"{h[..8]}-{h[8..12]}-{h[12..16]}-{h[16..20]}-{h[20..]}";
    }

    private static ulong Fnv(string input)
    {
        var hash = Offset;
        foreach (var b in Encoding.UTF8.GetBytes(input))
        {
            hash ^= b;
            hash = unchecked(hash * Prime);
        }
        return hash;
    }
}

/// <summary>Collects the images a deck uses as model assets, keyed by the SHA-256 of their bytes.</summary>
internal sealed class ImageCatalog
{
    private readonly Dictionary<string, M.ImageAsset> assets = [];
    private readonly Dictionary<Uri, string> byPart = [];

    public IEnumerable<M.ImageAsset> Assets => assets.Values;

    /// <summary>The asset id of the image a part points at by relationship id, or null.</summary>
    public string? Add(OpenXmlPart owner, string relationshipId)
    {
        OpenXmlPart? part;
        try
        {
            part = owner.GetPartById(relationshipId);
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
        if (part is not ImagePart image) return null;
        if (byPart.TryGetValue(image.Uri, out var known)) return known;
        byte[] data;
        using (var stream = image.GetStream(FileMode.Open, FileAccess.Read))
        using (var copy = new MemoryStream())
        {
            stream.CopyTo(copy);
            data = copy.ToArray();
        }
        var id = Convert.ToHexStringLower(SHA256.HashData(data));
        if (!assets.ContainsKey(id))
        {
            var (w, h) = ImageSize.Of(data);
            assets[id] = new M.ImageAsset
            {
                Id = id,
                ContentType = ContentType(image.ContentType, data),
                Data = ByteString.CopyFrom(data),
                PixelWidth = w,
                PixelHeight = h,
            };
        }
        byPart[image.Uri] = id;
        return id;
    }

    private static string ContentType(string declared, byte[] data)
    {
        if (data.Length > 8 && data[0] == 0x89 && data[1] == 0x50) return "image/png";
        if (data.Length > 3 && data[0] == 0xFF && data[1] == 0xD8) return "image/jpeg";
        if (data.Length > 3 && data[0] == 'G' && data[1] == 'I' && data[2] == 'F') return "image/gif";
        return declared switch
        {
            "image/jpg" => "image/jpeg",
            _ => declared,
        };
    }
}

/// <summary>Pixel size from PNG, JPEG, GIF and BMP headers (0 × 0 for other formats).</summary>
internal static class ImageSize
{
    public static (int Width, int Height) Of(byte[] d)
    {
        try
        {
            if (d.Length > 24 && d[0] == 0x89 && d[1] == 0x50)
            {
                return (BigEndian(d, 16), BigEndian(d, 20));
            }
            if (d.Length > 10 && d[0] == 'G' && d[1] == 'I' && d[2] == 'F')
            {
                return (d[6] | (d[7] << 8), d[8] | (d[9] << 8));
            }
            if (d.Length > 26 && d[0] == 'B' && d[1] == 'M')
            {
                return (BitConverter.ToInt32(d, 18), Math.Abs(BitConverter.ToInt32(d, 22)));
            }
            if (d.Length > 4 && d[0] == 0xFF && d[1] == 0xD8)
            {
                var i = 2;
                while (i + 9 < d.Length)
                {
                    if (d[i] != 0xFF) { i++; continue; }
                    var marker = d[i + 1];
                    if (marker is >= 0xC0 and <= 0xCF && marker is not 0xC4 and not 0xC8 and not 0xCC)
                    {
                        return ((d[i + 7] << 8) | d[i + 8], (d[i + 5] << 8) | d[i + 6]);
                    }
                    i += 2 + ((d[i + 2] << 8) | d[i + 3]);
                }
            }
        }
        catch (ArgumentException)
        {
        }
        return (0, 0);
    }

    private static int BigEndian(byte[] d, int at) => (d[at] << 24) | (d[at + 1] << 16) | (d[at + 2] << 8) | d[at + 3];
}

/// <summary>
/// Evaluates DrawingML guide formulas (a:gd fmla) for custom geometry whose paths use guide names.
/// </summary>
internal sealed class Guides
{
    private readonly Dictionary<string, double> values = [];

    public Guides(double w, double h)
    {
        var ss = Math.Min(w, h);
        var ls = Math.Max(w, h);
        values["w"] = w; values["h"] = h; values["l"] = 0; values["t"] = 0; values["r"] = w; values["b"] = h;
        values["hc"] = w / 2; values["vc"] = h / 2; values["ss"] = ss; values["ls"] = ls;
        values["wd2"] = w / 2; values["wd3"] = w / 3; values["wd4"] = w / 4; values["wd5"] = w / 5; values["wd6"] = w / 6;
        values["wd8"] = w / 8; values["wd10"] = w / 10; values["wd12"] = w / 12; values["wd32"] = w / 32;
        values["hd2"] = h / 2; values["hd3"] = h / 3; values["hd4"] = h / 4; values["hd5"] = h / 5; values["hd6"] = h / 6;
        values["hd8"] = h / 8; values["hd10"] = h / 10; values["hd12"] = h / 12; values["hd32"] = h / 32;
        values["ssd2"] = ss / 2; values["ssd4"] = ss / 4; values["ssd6"] = ss / 6; values["ssd8"] = ss / 8;
        values["ssd16"] = ss / 16; values["ssd32"] = ss / 32;
        values["cd2"] = 10_800_000; values["cd4"] = 5_400_000; values["cd8"] = 2_700_000;
        values["3cd4"] = 16_200_000; values["3cd8"] = 8_100_000; values["5cd8"] = 13_500_000; values["7cd8"] = 18_900_000;
    }

    public void Define(string name, string formula) => values[name] = Evaluate(formula);

    public double Value(string token) =>
        values.TryGetValue(token, out var v) ? v
        : double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) ? n : 0;

    private double Evaluate(string formula)
    {
        var p = formula.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        double A(int i) => i < p.Length ? Value(p[i]) : 0;
        const double Deg = Math.PI / 180 / 60_000;
        return p.Length == 0 ? 0 : p[0] switch
        {
            "val" => A(1),
            "*/" => A(3) == 0 ? 0 : A(1) * A(2) / A(3),
            "+-" => A(1) + A(2) - A(3),
            "+/" => A(3) == 0 ? 0 : (A(1) + A(2)) / A(3),
            "?:" => A(1) > 0 ? A(2) : A(3),
            "abs" => Math.Abs(A(1)),
            "at2" => Math.Atan2(A(2), A(1)) / Deg,
            "cat2" => A(1) * Math.Cos(Math.Atan2(A(3), A(2))),
            "sat2" => A(1) * Math.Sin(Math.Atan2(A(3), A(2))),
            "cos" => A(1) * Math.Cos(A(2) * Deg),
            "sin" => A(1) * Math.Sin(A(2) * Deg),
            "tan" => A(1) * Math.Tan(A(2) * Deg),
            "max" => Math.Max(A(1), A(2)),
            "min" => Math.Min(A(1), A(2)),
            "mod" => Math.Sqrt(A(1) * A(1) + A(2) * A(2) + A(3) * A(3)),
            "pin" => A(2) < A(1) ? A(1) : A(2) > A(3) ? A(3) : A(2),
            "sqrt" => Math.Sqrt(Math.Max(0, A(1))),
            _ => 0,
        };
    }
}
