using Artiwright.Engine.Common;

namespace Artiwright.Engine.Pptx.Write;

/// <summary>
/// Static XML for the parts every deck needs before themes, masters and layouts are modeled.
/// Authored from ECMA-376 Part 1; values are Artiwright's own defaults.
/// </summary>
internal static class Templates
{
    /// <summary>
    /// Theme part XML. A format scheme needs at least three fill, line, effect and background
    /// styles, otherwise Office reports the file as damaged (ThemeMinimums).
    /// </summary>
    public static string Theme(ThemeValues t) => $"""
        <a:theme xmlns:a="{Ns.A}" name="{X(t.Name)}">
          <a:themeElements>
            <a:clrScheme name="{X(t.Name)}">
              <a:dk1><a:srgbClr val="{t.Dk1}"/></a:dk1>
              <a:lt1><a:srgbClr val="{t.Lt1}"/></a:lt1>
              <a:dk2><a:srgbClr val="{t.Dk2}"/></a:dk2>
              <a:lt2><a:srgbClr val="{t.Lt2}"/></a:lt2>
              <a:accent1><a:srgbClr val="{t.Accent1}"/></a:accent1>
              <a:accent2><a:srgbClr val="{t.Accent2}"/></a:accent2>
              <a:accent3><a:srgbClr val="{t.Accent3}"/></a:accent3>
              <a:accent4><a:srgbClr val="{t.Accent4}"/></a:accent4>
              <a:accent5><a:srgbClr val="{t.Accent5}"/></a:accent5>
              <a:accent6><a:srgbClr val="{t.Accent6}"/></a:accent6>
              <a:hlink><a:srgbClr val="{t.Hlink}"/></a:hlink>
              <a:folHlink><a:srgbClr val="{t.FolHlink}"/></a:folHlink>
            </a:clrScheme>
            <a:fontScheme name="{X(t.Name)}">
              <a:majorFont><a:latin typeface="{X(t.MajorLatin)}"/><a:ea typeface="{X(t.MajorEastAsian)}"/><a:cs typeface="{X(t.MajorComplex)}"/></a:majorFont>
              <a:minorFont><a:latin typeface="{X(t.MinorLatin)}"/><a:ea typeface="{X(t.MinorEastAsian)}"/><a:cs typeface="{X(t.MinorComplex)}"/></a:minorFont>
            </a:fontScheme>
            <a:fmtScheme name="{X(t.Name)}">
              <a:fillStyleLst>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"><a:tint val="67000"/><a:satMod val="105000"/></a:schemeClr></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill>
              </a:fillStyleLst>
              <a:lnStyleLst>
                <a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>
                <a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>
                <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>
              </a:lnStyleLst>
              <a:effectStyleLst>
                <a:effectStyle><a:effectLst/></a:effectStyle>
                <a:effectStyle><a:effectLst/></a:effectStyle>
                <a:effectStyle><a:effectLst/></a:effectStyle>
              </a:effectStyleLst>
              <a:bgFillStyleLst>
                <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>
                <a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill>
              </a:bgFillStyleLst>
            </a:fmtScheme>
          </a:themeElements>
          <a:objectDefaults/>
          <a:extraClrSchemeLst/>
        </a:theme>
        """;

    private static string X(string value) => System.Security.SecurityElement.Escape(value) ?? string.Empty;

    private const string EmptyShapeTree = """
        <p:spTree>
          <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
        </p:spTree>
        """;

    private const string DefaultRun = """
        <a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>
        """;

    /// <summary>Slide master with a standard color map and text styles. {0} = relationship id of the blank layout.</summary>
    public static string Master(string layoutRelationshipId) => $"""
        <p:sldMaster {Ns.PmlRootDecl}>
          <p:cSld>
            <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
            {EmptyShapeTree}
          </p:cSld>
          <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
          <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="{layoutRelationshipId}"/></p:sldLayoutIdLst>
          <p:txStyles>
            <p:titleStyle>
              <a:lvl1pPr algn="l"><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr>
            </p:titleStyle>
            <p:bodyStyle>
              <a:lvl1pPr marL="228600" indent="-228600" algn="l"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="2800" kern="1200">{DefaultRun}</a:defRPr></a:lvl1pPr>
            </p:bodyStyle>
            <p:otherStyle>
              <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
              <a:lvl1pPr><a:defRPr sz="1800" kern="1200">{DefaultRun}</a:defRPr></a:lvl1pPr>
            </p:otherStyle>
          </p:txStyles>
        </p:sldMaster>
        """;

    public const string BlankLayout = $"""
        <p:sldLayout {Ns.PmlRootDecl} type="blank" preserve="1">
          <p:cSld name="Blank">{EmptyShapeTree}</p:cSld>
          <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
        </p:sldLayout>
        """;

    public const string DefaultTextStyle = $"""
        <p:defaultTextStyle {Ns.PmlRootDecl}>
          <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
          <a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200">{DefaultRun}</a:defRPr></a:lvl1pPr>
        </p:defaultTextStyle>
        """;

    public const string CoreProperties = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Artiwright</dc:creator></cp:coreProperties>
        """;

    /// <summary>Default master text styles, used when the model does not define any.</summary>
    public const string DefaultTextStyles = $"""
        <p:txStyles {Ns.PmlRootDecl}>
          <p:titleStyle>
            <a:lvl1pPr algn="l"><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr>
          </p:titleStyle>
          <p:bodyStyle>
            <a:lvl1pPr marL="228600" indent="-228600" algn="l"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="2800" kern="1200">{DefaultRun}</a:defRPr></a:lvl1pPr>
          </p:bodyStyle>
          <p:otherStyle>
            <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
            <a:lvl1pPr><a:defRPr sz="1800" kern="1200">{DefaultRun}</a:defRPr></a:lvl1pPr>
          </p:otherStyle>
        </p:txStyles>
        """;

    /// <summary>Notes master: slide image and notes body placeholders on a portrait notes page.</summary>
    public const string NotesMaster = $"""
        <p:notesMaster {Ns.PmlRootDecl}>
          <p:cSld>
            <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
            <p:spTree>
              <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
              <p:sp>
                <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr>
              </p:sp>
              <p:sp>
                <p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                <p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit notes</a:t></a:r></a:p></p:txBody>
              </p:sp>
            </p:spTree>
          </p:cSld>
          <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
          <p:notesStyle>
            <a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200">{DefaultRun}</a:defRPr></a:lvl1pPr>
          </p:notesStyle>
        </p:notesMaster>
        """;
}
