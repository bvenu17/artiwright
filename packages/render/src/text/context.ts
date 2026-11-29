import type { pb } from "@artiwright/model";
import type { ColorContext } from "../color.js";
import type { ThemeFonts } from "./fonts.js";

/** What text anywhere on a slide inherits: colors, master text styles, theme fonts, the slide number. */
export interface TextContext {
  colors: ColorContext;
  master: pb.MasterTextStyles | undefined;
  fonts: ThemeFonts;
  slideNumber: number;
}
