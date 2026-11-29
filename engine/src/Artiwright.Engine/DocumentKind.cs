namespace Artiwright.Engine;

public enum DocumentKind
{
    Presentation,
    Spreadsheet,
}

public static class DocumentKindParser
{
    public static DocumentKind Parse(string value) => value.ToLowerInvariant() switch
    {
        "presentation" or "pptx" => DocumentKind.Presentation,
        "spreadsheet" or "xlsx" => DocumentKind.Spreadsheet,
        _ => throw new ArgumentException($"Unknown document kind '{value}'. Use 'presentation' or 'spreadsheet'.", nameof(value)),
    };

    public static DocumentKind FromPath(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".pptx" => DocumentKind.Presentation,
        ".xlsx" => DocumentKind.Spreadsheet,
        var ext => throw new ArgumentException($"Unsupported file extension '{ext}'. Expected .pptx or .xlsx.", nameof(path)),
    };
}
