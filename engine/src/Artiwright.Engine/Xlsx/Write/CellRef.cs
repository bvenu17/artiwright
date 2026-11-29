using System.Text.RegularExpressions;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>A1 addresses: "B2" is row 1, column 1 (0-based).</summary>
public static partial class CellRef
{
    public const uint MaxRows = 1_048_576;
    public const uint MaxColumns = 16_384;

    public static string Column(uint index)
    {
        var name = "";
        for (var n = index + 1; n > 0; n = (n - 1) / 26)
        {
            name = (char)('A' + (n - 1) % 26) + name;
        }
        return name;
    }

    public static string Address(uint row, uint column) => $"{Column(column)}{row + 1}";

    public static (uint Row, uint Column) Parse(string address)
    {
        var m = CellPattern().Match(address);
        if (!m.Success)
        {
            throw new ArgumentException($"'{address}' is not a cell address like \"B2\".");
        }
        uint column = 0;
        foreach (var ch in m.Groups[1].Value.ToUpperInvariant())
        {
            column = column * 26 + (uint)(ch - 'A' + 1);
        }
        var row = uint.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        if (row < 1 || row > MaxRows || column > MaxColumns)
        {
            throw new ArgumentException($"'{address}' is outside a worksheet (A1:XFD1048576).");
        }
        return (row - 1, column - 1);
    }

    /// <summary>"A1:C3" (or a single cell) as its top-left and bottom-right corners.</summary>
    public static (uint Row1, uint Column1, uint Row2, uint Column2) ParseRange(string range)
    {
        var parts = range.Split(':');
        if (parts.Length is < 1 or > 2)
        {
            throw new ArgumentException($"'{range}' is not a range like \"A1:C3\".");
        }
        var a = Parse(parts[0]);
        var b = parts.Length == 2 ? Parse(parts[1]) : a;
        return (Math.Min(a.Row, b.Row), Math.Min(a.Column, b.Column), Math.Max(a.Row, b.Row), Math.Max(a.Column, b.Column));
    }

    public static string Range(uint row1, uint column1, uint row2, uint column2) =>
        row1 == row2 && column1 == column2 ? Address(row1, column1) : $"{Address(row1, column1)}:{Address(row2, column2)}";

    /// <summary>Strips "$" so "$A$1:$B$2" parses like "A1:B2".</summary>
    public static string Relative(string reference) => reference.Replace("$", "", StringComparison.Ordinal);

    [GeneratedRegex(@"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")]
    private static partial Regex CellPattern();
}
