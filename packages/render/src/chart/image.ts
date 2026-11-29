import { DEFAULT_THEME_FONTS, type pb } from "@artiwright/model";
import { colorContext } from "../color.js";
import { createSurface, encode } from "../host.js";
import { drawChart } from "./draw.js";

/**
 * One chart as a PNG at `scale` times its size (transparent outside the chart's own background),
 * with the deck's theme colors and fonts. The engine embeds it as the picture readers show when
 * they cannot draw the chart (Office 2016 chart types in LibreOffice, Google Slides, older Office).
 */
export function chartImage(
  presentation: pb.Presentation,
  chart: pb.Chart,
  width: number,
  height: number,
  scale = 2,
): Promise<Uint8Array> {
  const surface = createSurface(width * scale, height * scale);
  surface.ctx.scale(scale, scale);
  drawChart(
    surface.ctx,
    chart,
    { x: 0, y: 0, w: width, h: height },
    {
      colors: colorContext(presentation.theme),
      fonts: {
        major: presentation.theme?.fonts?.majorLatin || DEFAULT_THEME_FONTS.heading,
        minor: presentation.theme?.fonts?.minorLatin || DEFAULT_THEME_FONTS.body,
      },
    },
  );
  return encode(surface, { format: "png" });
}
