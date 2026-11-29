using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Artiwright.Engine.Common;
using A = DocumentFormat.OpenXml.Drawing;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;
using Svg = DocumentFormat.OpenXml.Office2019.Drawing.SVG;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>
/// Writes p:pic elements. Image parts are created once per asset and shared by every slide that uses them.
/// </summary>
internal sealed class PictureWriter(IReadOnlyDictionary<string, M.ImageAsset> assets)
{
    // Extension URI Office uses for the SVG blip (MS-ODRAWXML).
    private const string SvgBlipExtensionUri = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    private readonly Dictionary<string, ImagePart> parts = [];

    /// <summary>Reuses an image part already in the package for an asset (imported decks).</summary>
    public void Known(string assetId, ImagePart part) => parts.TryAdd(assetId, part);

    /// <summary>The relationship id from <paramref name="owner"/> to an asset's image part, adding the part if needed.</summary>
    public string Relationship(string assetId, OpenXmlPart owner) => RelationshipFor(assetId, owner, raster: false);

    public P.Picture Write(M.Element element, uint shapeId, OpenXmlPart owner)
    {
        var picture = element.Picture;
        var rasterId = RelationshipFor(picture.ImageId, owner, raster: true);

        var blip = new A.Blip { Embed = rasterId };
        if (picture.HasAlpha && picture.Alpha < 100_000)
        {
            blip.AppendChild(new A.AlphaModulationFixed { Amount = Math.Clamp(picture.Alpha, 0, 100_000) });
        }
        if (DrawingMapper.Lum(picture.Lum) is { } lum)
        {
            blip.AppendChild(lum);
        }
        if (picture.Duotone is { Dark: { } dark, Light: { } light })
        {
            blip.AppendChild(new A.Duotone(DrawingMapper.Color(dark), DrawingMapper.Color(light)));
        }
        if (picture.SvgImageId.Length > 0)
        {
            var svgId = RelationshipFor(picture.SvgImageId, owner, raster: false);
            blip.AppendChild(new A.BlipExtensionList(new A.BlipExtension(new Svg.SVGBlip { Embed = svgId }) { Uri = SvgBlipExtensionUri }));
        }

        var blipFill = new P.BlipFill(blip);
        if (picture.Crop is { } c && (c.Left | c.Top | c.Right | c.Bottom) != 0)
        {
            blipFill.AppendChild(new A.SourceRectangle { Left = c.Left, Top = c.Top, Right = c.Right, Bottom = c.Bottom });
        }
        blipFill.AppendChild(new A.Stretch(new A.FillRectangle()));

        var nvProps = new P.NonVisualDrawingProperties
        {
            Id = shapeId,
            Name = string.IsNullOrWhiteSpace(element.Name) ? $"Picture {shapeId}" : element.Name,
        };
        if (element.Description.Length > 0)
        {
            nvProps.Description = element.Description;
        }

        return new P.Picture(
            new P.NonVisualPictureProperties(
                nvProps,
                new P.NonVisualPictureDrawingProperties(new A.PictureLocks { NoGrouping = element.Placeholder is not null ? true : null, NoChangeAspect = true }),
                Placeholders.AppProperties(element.Placeholder)),
            blipFill,
            ShapeProperties(element, picture));
    }

    private static P.ShapeProperties ShapeProperties(M.Element element, M.Picture picture)
    {
        var frame = element.Frame ?? new M.Rect();
        var xfrm = new A.Transform2D(
            new A.Offset { X = frame.X, Y = frame.Y },
            new A.Extents { Cx = Math.Max(0, frame.Width), Cy = Math.Max(0, frame.Height) });
        if (element.Transform is { } t)
        {
            if (t.Rotation != 0) xfrm.Rotation = ((t.Rotation % 21_600_000) + 21_600_000) % 21_600_000;
            if (t.FlipH) xfrm.HorizontalFlip = true;
            if (t.FlipV) xfrm.VerticalFlip = true;
        }

        var preset = picture.Preset.Length > 0 ? picture.Preset : "rect";
        var guides = new A.AdjustValueList(picture.Adjust.Select(a => new A.ShapeGuide
        {
            Name = a.Name,
            Formula = "val " + a.Value.ToString(CultureInfo.InvariantCulture),
        }));
        var props = new P.ShapeProperties(xfrm, new A.PresetGeometry(guides) { Preset = Enums.Check(new A.ShapeTypeValues(preset), "preset geometry") });
        if (DrawingMapper.Outline(picture.Line) is { } outline) props.AppendChild(outline);
        if (DrawingMapper.Effects(picture.Effects) is { } effects) props.AppendChild(effects);
        return props;
    }

    private string RelationshipFor(string assetId, OpenXmlPart owner, bool raster)
    {
        // An image already in the package (imported decks) is shared whatever its format.
        if (parts.TryGetValue(assetId, out var known))
        {
            var knownRel = owner.Parts.FirstOrDefault(p => p.OpenXmlPart == known);
            return knownRel.OpenXmlPart is null ? owner.CreateRelationshipToPart(known) : knownRel.RelationshipId;
        }
        if (!assets.TryGetValue(assetId, out var asset))
        {
            throw new ArgumentException($"Picture references image '{assetId}', which is not in the presentation's images.");
        }
        var type = asset.ContentType switch
        {
            "image/png" => ImagePartType.Png,
            "image/jpeg" => ImagePartType.Jpeg,
            "image/gif" => ImagePartType.Gif,
            "image/svg+xml" => ImagePartType.Svg,
            var other => throw new ArgumentException($"Image content type '{other}' is not supported. Use PNG, JPEG, GIF or SVG."),
        };
        if (raster && type == ImagePartType.Svg)
        {
            throw new ArgumentException("An SVG picture needs a PNG, JPEG or GIF fallback as its main image.");
        }

        var part = owner switch
        {
            SlidePart s => s.AddImagePart(type),
            SlideLayoutPart l => l.AddImagePart(type),
            SlideMasterPart m => m.AddImagePart(type),
            _ => throw new InvalidOperationException($"Pictures are not supported in {owner.GetType().Name}."),
        };
        using (var stream = new MemoryStream(asset.Data.ToByteArray(), writable: false))
        {
            part.FeedData(stream);
        }
        parts[assetId] = part;
        return owner.GetIdOfPart(part);
    }
}
