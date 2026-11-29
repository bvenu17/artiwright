using System.Text;
using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using A16 = DocumentFormat.OpenXml.Office2016.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using P14 = DocumentFormat.OpenXml.Office2010.PowerPoint;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>
/// Stores model creation ids in the file with the extensions PowerPoint itself uses, so object
/// identity (and the agent-facing anchors derived from it) survives a save and re-open:
/// a16:creationId (a GUID) on each drawing object and p14:creationId (a 32-bit value) in each slide's p:cSld.
/// </summary>
public static class CreationIds
{
    private const string DrawingUri = "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}";
    private const string SlideUri = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}";
    private const string A16Ns = "http://schemas.microsoft.com/office/drawing/2014/main";
    private const string P14Ns = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    /// <summary>Adds a16:creationId to the element's own cNvPr when the creation id is a GUID.</summary>
    public static void Stamp(OpenXmlElement? written, string creationId)
    {
        if (written is null || !Guid.TryParse(creationId, out var guid))
        {
            return;
        }
        var nv = written.Descendants<P.NonVisualDrawingProperties>().FirstOrDefault();
        if (nv is null)
        {
            return;
        }
        var id = new A16.CreationId { Id = guid.ToString("B").ToUpperInvariant() };
        id.AddNamespaceDeclaration("a16", A16Ns);
        nv.NonVisualDrawingPropertiesExtensionList = new A.NonVisualDrawingPropertiesExtensionList(
            new A.NonVisualDrawingPropertiesExtension(id) { Uri = DrawingUri });
    }

    /// <summary>Adds p14:creationId to a slide: FNV-1a (32-bit) of the creation id, never 0.</summary>
    public static void Stamp(P.Slide slide, string creationId)
    {
        if (creationId.Length == 0)
        {
            return;
        }
        var value = new P14.CreationId { Val = SlideValue(creationId) };
        value.AddNamespaceDeclaration("p14", P14Ns);
        // PowerPoint keeps it in the extension list of p:cSld (after the shape tree).
        var data = slide.CommonSlideData ?? throw new InvalidOperationException("Slide has no p:cSld.");
        data.CommonSlideDataExtensionList = new P.CommonSlideDataExtensionList(
            new P.CommonSlideDataExtension(value) { Uri = SlideUri });
    }

    public static uint SlideValue(string creationId)
    {
        var hash = 2166136261u;
        foreach (var b in Encoding.UTF8.GetBytes(creationId))
        {
            hash = unchecked((hash ^ b) * 16777619u);
        }
        return hash == 0 ? 1u : hash;
    }
}
