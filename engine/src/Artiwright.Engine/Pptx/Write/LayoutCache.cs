using DocumentFormat.OpenXml.Packaging;
using Google.Protobuf;
using M = Artiwright.Model.V1;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>
/// Remembers the XML written for slide layouts. The same layouts are exported again and again
/// (every deck from the standard template, every re-export of a deck), and building them is most
/// of the fixed cost of an export. A layout's XML depends only on its model, so the model bytes
/// are the key. Layouts with relationships of their own (pictures, hyperlinks) are not cached,
/// because their XML refers to relationship ids.
/// </summary>
public static class LayoutCache
{
    private const int Capacity = 256;
    private static readonly Dictionary<ByteString, byte[]> Entries = [];
    private static readonly Lock Gate = new();

    /// <summary>Writes the layout part from the cache, or builds it and caches the result.</summary>
    public static void Write(SlideLayoutPart part, M.Layout layout, Func<DocumentFormat.OpenXml.Presentation.SlideLayout> build)
    {
        var key = layout.ToByteString();
        byte[]? xml;
        lock (Gate)
        {
            Entries.TryGetValue(key, out xml);
        }
        if (xml is not null)
        {
            using var stream = part.GetStream(FileMode.Create, FileAccess.Write);
            stream.Write(xml);
            return;
        }

        part.SlideLayout = build();
        // Only the link to the master: nothing in the XML depends on this package's relationship ids.
        if (part.Parts.Count() != 1 || part.ExternalRelationships.Any() || part.HyperlinkRelationships.Any())
        {
            return;
        }
        part.SlideLayout.Save();
        using var saved = part.GetStream(FileMode.Open, FileAccess.Read);
        using var copy = new MemoryStream();
        saved.CopyTo(copy);
        lock (Gate)
        {
            if (Entries.Count >= Capacity)
            {
                Entries.Clear();
            }
            Entries[key] = copy.ToArray();
        }
    }

    public static void Clear()
    {
        lock (Gate)
        {
            Entries.Clear();
        }
    }
}
