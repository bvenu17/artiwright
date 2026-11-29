using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Artiwright.Engine.Xlsx.Write;

namespace Artiwright.Engine.Xlsx.Read;

/// <summary>
/// Moves the relative references of a formula by a number of rows and columns, as Excel does when
/// it fills a formula (and as shared formulas are defined): "B2*(1+$C$1)" moved one row down is
/// "B3*(1+$C$1)". Text in quotes, sheet names, defined names, functions and table references stay.
/// </summary>
public static partial class FormulaShift
{
    public static string Shift(string formula, int rows, int columns)
    {
        if (rows == 0 && columns == 0) return formula;
        var out_ = new StringBuilder(formula.Length + 8);
        var i = 0;
        while (i < formula.Length)
        {
            var ch = formula[i];
            // String literals: copied as is ("" is an escaped quote).
            if (ch == '"')
            {
                var end = i + 1;
                while (end < formula.Length && !(formula[end] == '"' && (end + 1 >= formula.Length || formula[end + 1] != '"'))) end += formula[end] == '"' ? 2 : 1;
                out_.Append(formula, i, Math.Min(formula.Length, end + 1) - i);
                i = end + 1;
                continue;
            }
            // Quoted sheet names: 'My Sheet'!A1 — copy the name, then shift what follows.
            if (ch == '\'')
            {
                var end = i + 1;
                while (end < formula.Length && !(formula[end] == '\'' && (end + 1 >= formula.Length || formula[end + 1] != '\''))) end += formula[end] == '\'' ? 2 : 1;
                out_.Append(formula, i, Math.Min(formula.Length, end + 1) - i);
                i = end + 1;
                continue;
            }
            // Structured references: Table[Column] — no cell references inside.
            if (ch == '[')
            {
                var depth = 0;
                var end = i;
                do
                {
                    if (formula[end] == '[') depth++;
                    else if (formula[end] == ']') depth--;
                    end++;
                }
                while (end < formula.Length && depth > 0);
                out_.Append(formula, i, end - i);
                i = end;
                continue;
            }
            if (char.IsLetter(ch) || ch == '$' || ch == '_' || char.IsDigit(ch))
            {
                var m = Token().Match(formula, i);
                if (m.Success && m.Index == i)
                {
                    var token = m.Value;
                    var next = i + token.Length < formula.Length ? formula[i + token.Length] : '\0';
                    // A name or function (followed by "(" or not a reference) stays as written.
                    if (next != '(' && next != '!' && TryShift(token, rows, columns, out var moved))
                    {
                        out_.Append(moved);
                    }
                    else
                    {
                        out_.Append(token);
                    }
                    i += token.Length;
                    continue;
                }
            }
            out_.Append(ch);
            i++;
        }
        return out_.ToString();
    }

    /// <summary>
    /// The formula with references to sheet <paramref name="from"/> pointing at <paramref name="to"/>,
    /// as renaming a sheet in Excel rewrites them: "SUM(Inputs!B2:B5)" → "SUM('Q1 Plan'!B2:B5)".
    /// Names compare without regard to case; text in quotes stays.
    /// </summary>
    public static string RenameSheet(string formula, string from, string to)
    {
        var out_ = new StringBuilder(formula.Length + 8);
        var changed = false;
        var i = 0;
        while (i < formula.Length)
        {
            var ch = formula[i];
            if (ch == '"')
            {
                var end = i + 1;
                while (end < formula.Length && !(formula[end] == '"' && (end + 1 >= formula.Length || formula[end + 1] != '"'))) end += formula[end] == '"' ? 2 : 1;
                out_.Append(formula, i, Math.Min(formula.Length, end + 1) - i);
                i = end + 1;
                continue;
            }
            if (ch == '\'')
            {
                var end = i + 1;
                while (end < formula.Length && !(formula[end] == '\'' && (end + 1 >= formula.Length || formula[end + 1] != '\''))) end += formula[end] == '\'' ? 2 : 1;
                var name = formula.Substring(i + 1, Math.Max(0, Math.Min(formula.Length, end) - i - 1)).Replace("''", "'");
                if (end + 1 < formula.Length && formula[end + 1] == '!' && string.Equals(name, from, StringComparison.OrdinalIgnoreCase))
                {
                    out_.Append(QuoteSheet(to));
                    changed = true;
                }
                else
                {
                    out_.Append(formula, i, Math.Min(formula.Length, end + 1) - i);
                }
                i = end + 1;
                continue;
            }
            if (char.IsLetter(ch) || ch == '_')
            {
                var m = Token().Match(formula, i);
                if (m.Success && m.Index == i)
                {
                    var after = i + m.Length;
                    var previous = i > 0 ? formula[i - 1] : '\0';
                    var bare = !(char.IsLetterOrDigit(previous) || previous is '_' or '.' or '$');
                    if (bare && after < formula.Length && formula[after] == '!' && string.Equals(m.Value, from, StringComparison.OrdinalIgnoreCase))
                    {
                        out_.Append(QuoteSheet(to));
                        changed = true;
                    }
                    else
                    {
                        out_.Append(m.Value);
                    }
                    i = after;
                    continue;
                }
            }
            out_.Append(ch);
            i++;
        }
        return changed ? out_.ToString() : formula;
    }

    /// <summary>A sheet name as formulas write it: quoted unless it is a plain name.</summary>
    public static string QuoteSheet(string name) =>
        PlainSheet().IsMatch(name) && !Cell().IsMatch(name) ? name : $"'{name.Replace("'", "''")}'";

    [GeneratedRegex(@"^[A-Za-z_][A-Za-z0-9_.]*$")]
    private static partial Regex PlainSheet();

    /// <summary>A1, $A$1, A:A, $1:$3 — each moved by its relative parts. False when the token is not a reference.</summary>
    private static bool TryShift(string token, int rows, int columns, out string moved)
    {
        moved = token;
        var cell = Cell().Match(token);
        if (cell.Success)
        {
            var col = Column(cell.Groups[2].Value);
            var row = int.Parse(cell.Groups[4].Value, CultureInfo.InvariantCulture);
            if (col < 1 || col > CellRef.MaxColumns || row < 1 || row > CellRef.MaxRows) return false;
            var c = cell.Groups[1].Value == "$" ? col : col + columns;
            var r = cell.Groups[3].Value == "$" ? row : row + rows;
            moved = c < 1 || r < 1 ? "#REF!" : $"{cell.Groups[1].Value}{CellRef.Column((uint)(c - 1))}{cell.Groups[3].Value}{r}";
            return true;
        }
        return false;
    }

    private static int Column(string letters)
    {
        var n = 0;
        foreach (var ch in letters.ToUpperInvariant()) n = n * 26 + (ch - 'A' + 1);
        return n;
    }

    [GeneratedRegex(@"[$A-Za-z_\\][A-Za-z0-9_.$\\]*|\$?\d+")]
    private static partial Regex Token();

    [GeneratedRegex(@"^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$")]
    private static partial Regex Cell();
}
