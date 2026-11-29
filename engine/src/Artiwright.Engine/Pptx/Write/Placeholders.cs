using Artiwright.Engine.Common;
using M = Artiwright.Model.V1;
using P = DocumentFormat.OpenXml.Presentation;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>Maps model placeholder references to p:ph.</summary>
internal static class Placeholders
{
    public static P.ApplicationNonVisualDrawingProperties AppProperties(M.PlaceholderRef? placeholder)
    {
        var props = new P.ApplicationNonVisualDrawingProperties();
        if (placeholder is not null)
        {
            props.AppendChild(Shape(placeholder));
        }
        return props;
    }

    private static P.PlaceholderShape Shape(M.PlaceholderRef placeholder)
    {
        var ph = new P.PlaceholderShape();
        // "obj" is the default type, so it is omitted like PowerPoint does.
        P.PlaceholderValues? type = placeholder.Type switch
        {
            M.PlaceholderType.Title => P.PlaceholderValues.Title,
            M.PlaceholderType.CenterTitle => P.PlaceholderValues.CenteredTitle,
            M.PlaceholderType.Subtitle => P.PlaceholderValues.SubTitle,
            M.PlaceholderType.Body => P.PlaceholderValues.Body,
            M.PlaceholderType.Picture => P.PlaceholderValues.Picture,
            M.PlaceholderType.Chart => P.PlaceholderValues.Chart,
            M.PlaceholderType.Table => P.PlaceholderValues.Table,
            M.PlaceholderType.Date => P.PlaceholderValues.DateAndTime,
            M.PlaceholderType.Footer => P.PlaceholderValues.Footer,
            M.PlaceholderType.SlideNumber => P.PlaceholderValues.SlideNumber,
            _ => null,
        };
        if (type is not null) ph.Type = type;
        if (placeholder.Index != 0) ph.Index = placeholder.Index;
        ph.Size = placeholder.Size switch
        {
            M.PlaceholderSize.Half => P.PlaceholderSizeValues.Half,
            M.PlaceholderSize.Quarter => P.PlaceholderSizeValues.Quarter,
            _ => null,
        };
        if (placeholder.Vertical) ph.Orientation = P.DirectionValues.Vertical;
        return ph;
    }
}
