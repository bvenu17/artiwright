import { DEFAULT_THEME_FONTS, type pb } from "@artiwright/model";
import { type ColorContext, colorContext } from "./color.js";
import { useEmbeddedFonts } from "./text/fonts.js";
import type { ThemeFonts } from "./text/fonts.js";
import { px } from "./units.js";

/** Everything needed to draw one slide: the slide and the layout and master it inherits from. */
export interface Scene {
  readonly width: number;
  readonly height: number;
  readonly presentation: pb.Presentation;
  readonly slide: pb.Slide;
  readonly layout: pb.Layout | undefined;
  readonly master: pb.Master | undefined;
  readonly colors: ColorContext;
  readonly fonts: ThemeFonts;
  /** 0-based slide index. */
  readonly index: number;
}

const DEFAULT_SIZE = { width: 1280, height: 720 };

export function scene(presentation: pb.Presentation, index: number): Scene {
  const embedded = useEmbeddedFonts(presentation);
  const slide = presentation.slides[index];
  if (!slide) {
    throw new RangeError(
      `No slide ${index}: the deck has ${presentation.slides.length} slide(s) (0-based index).`,
    );
  }
  const layout = slide.layoutId
    ? presentation.layouts.find((l) => l.creationId === slide.layoutId)
    : presentation.layouts[0];
  // Decks with several masters: the layout names its master, which may have its own theme.
  const master =
    (layout?.masterId && presentation.additionalMasters.find((m) => m.creationId === layout.masterId)) ||
    presentation.master;
  const theme = master?.theme ?? presentation.theme;
  const size = presentation.slideSize;
  return {
    width: size ? px(size.width) : DEFAULT_SIZE.width,
    height: size ? px(size.height) : DEFAULT_SIZE.height,
    presentation,
    slide,
    layout,
    master,
    // The slide's color map, else its layout's, else the master's (a layout can invert the theme).
    colors: colorContext(theme, slide.colorMap ?? layout?.colorMap ?? master?.colorMap),
    fonts: {
      major: theme?.fonts?.majorLatin || DEFAULT_THEME_FONTS.heading,
      minor: theme?.fonts?.minorLatin || DEFAULT_THEME_FONTS.body,
      embedded,
    },
    index,
  };
}

/** The background that applies: the slide's own, else the layout's, else the master's. */
export function effectiveBackground(s: Scene): pb.Fill | undefined {
  return s.slide.background?.fill ?? s.layout?.background?.fill ?? s.master?.background?.fill;
}
