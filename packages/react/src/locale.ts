import { backstageMessages } from "./FoliBackstage.js";
import { canvasMessages } from "./FoliCanvas.js";
import { commentsMessages } from "./FoliComments.js";
import { contextMenuMessages } from "./FoliContextMenu.js";
import { navigationMessages } from "./FoliNavigation.js";
import { outlineMessages } from "./FoliOutline.js";
import { printPreviewMessages } from "./FoliPrintPreview.js";
import { rulerMessages } from "./FoliRuler.js";
import { statusBarMessages } from "./FoliStatusBar.js";
import type { FoliLocale } from "./messages.js";
import { toolbarMessages } from "./messages.js";

/**
 * Every string of every component, in English, once each (39.1): what a locale translates
 * (`FoliLocale.messages`).
 */
export const foliMessages = [
  ...new Set<FoliMessage>([
    ...toolbarMessages,
    ...statusBarMessages,
    ...contextMenuMessages,
    ...rulerMessages,
    ...backstageMessages,
    ...printPreviewMessages,
    ...outlineMessages,
    ...commentsMessages,
    ...navigationMessages,
    ...canvasMessages,
  ]),
];

/** One of `foliMessages`. */
export type FoliMessage =
  | (typeof toolbarMessages)[number]
  | (typeof statusBarMessages)[number]
  | (typeof contextMenuMessages)[number]
  | (typeof rulerMessages)[number]
  | (typeof backstageMessages)[number]
  | (typeof printPreviewMessages)[number]
  | (typeof outlineMessages)[number]
  | (typeof commentsMessages)[number]
  | (typeof navigationMessages)[number]
  | (typeof canvasMessages)[number];

/** A locale that translates every message (as Foli's shipped ones do). */
export interface CompleteLocale extends FoliLocale {
  readonly messages: Readonly<Record<FoliMessage, string>>;
}
