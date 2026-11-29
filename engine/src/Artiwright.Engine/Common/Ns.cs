namespace Artiwright.Engine.Common;

/// <summary>OOXML namespace URIs used when parts are authored from XML templates.</summary>
internal static class Ns
{
    public const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";

    /// <summary>Namespace declarations for the root element of a PresentationML template.</summary>
    public const string PmlRootDecl = $"xmlns:a=\"{A}\" xmlns:r=\"{R}\" xmlns:p=\"{P}\"";
}
