using DocumentFormat.OpenXml;
using M = Artiwright.Model.V1;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace Artiwright.Engine.Xlsx.Write;

/// <summary>A sheet's print setup and protection, to and from their worksheet elements.</summary>
internal static class PrintWriter
{
    public static S.SheetProtection? Protection(M.SheetProtection? p)
    {
        if (p is null) return null;
        var e = new S.SheetProtection { Sheet = true, Objects = true, Scenarios = true };
        if (p.PasswordHash.Length > 0) e.Password = p.PasswordHash;
        // In the file these attributes say what is locked: true = not allowed.
        if (p.FormatCells) e.FormatCells = false;
        if (p.FormatColumns) e.FormatColumns = false;
        if (p.FormatRows) e.FormatRows = false;
        if (p.InsertRows) e.InsertRows = false;
        if (p.InsertColumns) e.InsertColumns = false;
        if (p.DeleteRows) e.DeleteRows = false;
        if (p.DeleteColumns) e.DeleteColumns = false;
        if (p.Sort) e.Sort = false;
        if (p.AutoFilter) e.AutoFilter = false;
        if (p.NoSelectLocked) e.SelectLockedCells = true;
        if (p.NoSelectUnlocked) e.SelectUnlockedCells = true;
        return e;
    }

    public static M.SheetProtection? ReadProtection(S.SheetProtection? e)
    {
        if (e?.Sheet?.Value != true) return null;
        return new M.SheetProtection
        {
            PasswordHash = e.Password?.Value ?? "",
            FormatCells = e.FormatCells?.Value == false,
            FormatColumns = e.FormatColumns?.Value == false,
            FormatRows = e.FormatRows?.Value == false,
            InsertRows = e.InsertRows?.Value == false,
            InsertColumns = e.InsertColumns?.Value == false,
            DeleteRows = e.DeleteRows?.Value == false,
            DeleteColumns = e.DeleteColumns?.Value == false,
            Sort = e.Sort?.Value == false,
            AutoFilter = e.AutoFilter?.Value == false,
            NoSelectLocked = e.SelectLockedCells?.Value == true,
            NoSelectUnlocked = e.SelectUnlockedCells?.Value == true,
        };
    }

    public static S.PrintOptions? Options(M.PageSetup? p)
    {
        if (p is null || !(p.PrintGridLines || p.PrintHeadings || p.CenterHorizontally || p.CenterVertically)) return null;
        var e = new S.PrintOptions();
        if (p.PrintGridLines) e.GridLines = true;
        if (p.PrintHeadings) e.Headings = true;
        if (p.CenterHorizontally) e.HorizontalCentered = true;
        if (p.CenterVertically) e.VerticalCentered = true;
        return e;
    }

    public static S.PageMargins Margins(M.PageSetup? p)
    {
        var m = p?.Margins;
        return m is null
            ? new S.PageMargins { Left = 0.7, Right = 0.7, Top = 0.75, Bottom = 0.75, Header = 0.3, Footer = 0.3 }
            : new S.PageMargins { Left = m.Left, Right = m.Right, Top = m.Top, Bottom = m.Bottom, Header = m.Header, Footer = m.Footer };
    }

    public static S.PageSetup? Setup(M.PageSetup? p)
    {
        if (p is null) return null;
        var e = new S.PageSetup();
        var any = false;
        if (p.Orientation is "portrait" or "landscape")
        {
            e.Orientation = p.Orientation == "landscape" ? S.OrientationValues.Landscape : S.OrientationValues.Portrait;
            any = true;
        }
        if (p.PaperSize > 0) { e.PaperSize = p.PaperSize; any = true; }
        if (p.Scale is >= 10 and <= 400) { e.Scale = p.Scale; any = true; }
        if (p.HasFitToWidth) { e.FitToWidth = p.FitToWidth; any = true; }
        if (p.HasFitToHeight) { e.FitToHeight = p.FitToHeight; any = true; }
        return any ? e : null;
    }

    public static S.HeaderFooter? HeaderFooter(M.PageSetup? p)
    {
        if (p is null || (p.Header.Length == 0 && p.Footer.Length == 0)) return null;
        var e = new S.HeaderFooter();
        if (p.Header.Length > 0) e.OddHeader = new S.OddHeader(p.Header);
        if (p.Footer.Length > 0) e.OddFooter = new S.OddFooter(p.Footer);
        return e;
    }

    /// <summary>Fit to pages needs sheetPr/pageSetUpPr fitToPage.</summary>
    public static bool FitToPage(M.PageSetup? p) => p is not null && (p.HasFitToWidth || p.HasFitToHeight);

    public static M.PageSetup? Read(S.Worksheet ws)
    {
        var setup = ws.GetFirstChild<S.PageSetup>();
        var options = ws.GetFirstChild<S.PrintOptions>();
        var margins = ws.GetFirstChild<S.PageMargins>();
        var hf = ws.GetFirstChild<S.HeaderFooter>();
        var fit = ws.SheetProperties?.PageSetupProperties?.FitToPage?.Value == true;
        var p = new M.PageSetup();
        if (setup?.Orientation?.Value is { } o && setup.Orientation.HasValue) p.Orientation = o == S.OrientationValues.Landscape ? "landscape" : "portrait";
        if (setup?.PaperSize?.Value is { } paper) p.PaperSize = paper;
        if (setup?.Scale?.Value is { } scale && scale != 100) p.Scale = scale;
        if (fit)
        {
            p.FitToWidth = setup?.FitToWidth?.Value ?? 1;
            p.FitToHeight = setup?.FitToHeight?.Value ?? 1;
        }
        if (margins is not null && !(margins.Left?.Value == 0.7 && margins.Right?.Value == 0.7 && margins.Top?.Value == 0.75 && margins.Bottom?.Value == 0.75 && margins.Header?.Value == 0.3 && margins.Footer?.Value == 0.3))
        {
            p.Margins = new M.PageMargins
            {
                Left = margins.Left?.Value ?? 0.7, Right = margins.Right?.Value ?? 0.7,
                Top = margins.Top?.Value ?? 0.75, Bottom = margins.Bottom?.Value ?? 0.75,
                Header = margins.Header?.Value ?? 0.3, Footer = margins.Footer?.Value ?? 0.3,
            };
        }
        p.PrintGridLines = options?.GridLines?.Value == true;
        p.PrintHeadings = options?.Headings?.Value == true;
        p.CenterHorizontally = options?.HorizontalCentered?.Value == true;
        p.CenterVertically = options?.VerticalCentered?.Value == true;
        p.Header = hf?.OddHeader?.Text ?? "";
        p.Footer = hf?.OddFooter?.Text ?? "";
        return p.Equals(new M.PageSetup()) ? null : p;
    }
}
