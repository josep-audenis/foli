import { createElement, type ReactElement } from "react";

// Generated from lucide-static 1.81.0: ISC, a few from Feather under MIT; the notices are in
// LICENSE-lucide (published with this package) and THIRD_PARTY_NOTICES.md.
// Each entry: the item's key, the Lucide icon's name, its shapes (24-unit grid, 2-unit stroke).
type Shape = readonly [tag: string, attrs: Readonly<Record<string, string>>];

const SHAPES: Readonly<Record<string, readonly Shape[]>> = {
  undo: /* undo-2 */ [
    ["path", { d: "M9 14 4 9l5-5" }],
    ["path", { d: "M4 9h10.5a5.5 5.5 0 0 1 5.5 5.5a5.5 5.5 0 0 1-5.5 5.5H11" }],
  ],
  redo: /* redo-2 */ [
    ["path", { d: "m15 14 5-5-5-5" }],
    ["path", { d: "M20 9H9.5A5.5 5.5 0 0 0 4 14.5A5.5 5.5 0 0 0 9.5 20H13" }],
  ],
  bold: /* bold */ [
    ["path", { d: "M6 12h9a4 4 0 010 8H7a1 1 0 01-1-1V5a1 1 0 011-1h7a4 4 0 010 8" }],
  ],
  italic: /* italic */ [
    ["line", { x1: "19", x2: "10", y1: "4", y2: "4" }],
    ["line", { x1: "14", x2: "5", y1: "20", y2: "20" }],
    ["line", { x1: "15", x2: "9", y1: "4", y2: "20" }],
  ],
  underline: /* underline */ [
    ["path", { d: "M6 4v6a6 6 0 0 0 12 0V4" }],
    ["line", { x1: "4", x2: "20", y1: "20", y2: "20" }],
  ],
  strike: /* strikethrough */ [
    ["path", { d: "M16 4H9a3 3 0 0 0-2.83 4" }],
    ["path", { d: "M14 12a4 4 0 0 1 0 8H6" }],
    ["line", { x1: "4", x2: "20", y1: "12", y2: "12" }],
  ],
  link: /* link */ [
    ["path", { d: "M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71" }],
    ["path", { d: "M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71" }],
  ],
  textColor: /* baseline */ [
    ["path", { d: "M4 20h16" }],
    ["path", { d: "m6 16 6-12 6 12" }],
    ["path", { d: "M8 12h8" }],
  ],
  highlight: /* highlighter */ [
    ["path", { d: "m9 11-6 6v3h9l3-3" }],
    ["path", { d: "m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4" }],
  ],
  "align-start": /* text-align-start */ [
    ["path", { d: "M21 5H3" }],
    ["path", { d: "M15 12H3" }],
    ["path", { d: "M17 19H3" }],
  ],
  "align-center": /* text-align-center */ [
    ["path", { d: "M21 5H3" }],
    ["path", { d: "M17 12H7" }],
    ["path", { d: "M19 19H5" }],
  ],
  "align-end": /* text-align-end */ [
    ["path", { d: "M21 5H3" }],
    ["path", { d: "M21 12H9" }],
    ["path", { d: "M21 19H7" }],
  ],
  "align-justify": /* text-align-justify */ [
    ["path", { d: "M3 5h18" }],
    ["path", { d: "M3 12h18" }],
    ["path", { d: "M3 19h18" }],
  ],
  bulletList: /* list */ [
    ["path", { d: "M3 5h.01" }],
    ["path", { d: "M3 12h.01" }],
    ["path", { d: "M3 19h.01" }],
    ["path", { d: "M8 5h13" }],
    ["path", { d: "M8 12h13" }],
    ["path", { d: "M8 19h13" }],
  ],
  orderedList: /* list-ordered */ [
    ["path", { d: "M11 5h10" }],
    ["path", { d: "M11 12h10" }],
    ["path", { d: "M11 19h10" }],
    ["path", { d: "M4 4h1v5" }],
    ["path", { d: "M4 9h2" }],
    ["path", { d: "M6.5 20H3.4c0-1 2.6-1.925 2.6-3.5a1.5 1.5 0 0 0-2.6-1.02" }],
  ],
  multilevelList: /* list-tree */ [
    ["path", { d: "M8 5h13" }],
    ["path", { d: "M13 12h8" }],
    ["path", { d: "M13 19h8" }],
    ["path", { d: "M3 10a2 2 0 0 0 2 2h3" }],
    ["path", { d: "M3 5v12a2 2 0 0 0 2 2h3" }],
  ],
  outdent: /* list-indent-decrease */ [
    ["path", { d: "M21 5H11" }],
    ["path", { d: "M21 12H11" }],
    ["path", { d: "M21 19H11" }],
    ["path", { d: "m7 8-4 4 4 4" }],
  ],
  indent: /* list-indent-increase */ [
    ["path", { d: "M21 5H11" }],
    ["path", { d: "M21 12H11" }],
    ["path", { d: "M21 19H11" }],
    ["path", { d: "m3 8 4 4-4 4" }],
  ],
  newComment: /* message-square-plus */ [
    [
      "path",
      {
        d: "M22 17a2 2 0 0 1-2 2H6.828a2 2 0 0 0-1.414.586l-2.202 2.202A.71.71 0 0 1 2 21.286V5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2z",
      },
    ],
    ["path", { d: "M12 8v6" }],
    ["path", { d: "M9 11h6" }],
  ],
  trackChanges: /* file-pen-line */ [
    [
      "path",
      {
        d: "M14.364 13.634a2 2 0 0 0-.506.854l-.837 2.87a.5.5 0 0 0 .62.62l2.87-.837a2 2 0 0 0 .854-.506l4.013-4.009a1 1 0 0 0-3.004-3.004z",
      },
    ],
    ["path", { d: "M14.487 7.858A1 1 0 0 1 14 7V2" }],
    [
      "path",
      {
        d: "M20 19.645V20a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l2.516 2.516",
      },
    ],
    ["path", { d: "M8 18h1" }],
  ],
  previousChange: /* chevron-left */ [["path", { d: "m15 18-6-6 6-6" }]],
  nextChange: /* chevron-right */ [["path", { d: "m9 18 6-6-6-6" }]],
  acceptChange: /* check */ [["path", { d: "M20 6 9 17l-5-5" }]],
  rejectChange: /* x */ [
    ["path", { d: "M18 6 6 18" }],
    ["path", { d: "m6 6 12 12" }],
  ],
  acceptAll: /* check-check */ [
    ["path", { d: "M18 6 7 17l-5-5" }],
    ["path", { d: "m22 10-7.5 7.5L13 16" }],
  ],
  rejectAll: /* circle-x */ [
    ["circle", { cx: "12", cy: "12", r: "10" }],
    ["path", { d: "m15 9-6 6" }],
    ["path", { d: "m9 9 6 6" }],
  ],
  table: /* table */ [
    ["path", { d: "M12 3v18" }],
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 9h18" }],
    ["path", { d: "M3 15h18" }],
  ],
  cellShading: /* paint-bucket */ [
    ["path", { d: "M11 7 6 2" }],
    ["path", { d: "M18.992 12H2.041" }],
    [
      "path",
      {
        d: "M21.145 18.38A3.34 3.34 0 0 1 20 16.5a3.3 3.3 0 0 1-1.145 1.88c-.575.46-.855 1.02-.855 1.595A2 2 0 0 0 20 22a2 2 0 0 0 2-2.025c0-.58-.285-1.13-.855-1.595",
      },
    ],
    [
      "path",
      {
        d: "m8.5 4.5 2.148-2.148a1.205 1.205 0 0 1 1.704 0l7.296 7.296a1.205 1.205 0 0 1 0 1.704l-7.592 7.592a3.615 3.615 0 0 1-5.112 0l-3.888-3.888a3.615 3.615 0 0 1 0-5.112L5.67 7.33",
      },
    ],
  ],
  picture: /* image */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2", ry: "2" }],
    ["circle", { cx: "9", cy: "9", r: "2" }],
    ["path", { d: "m21 15-3.086-3.086a2 2 0 0 0-2.828 0L6 21" }],
  ],
  pageBreak: /* separator-horizontal */ [
    ["path", { d: "m16 16-4 4-4-4" }],
    ["path", { d: "M3 12h18" }],
    ["path", { d: "m8 8 4-4 4 4" }],
  ],
  horizontalRule: /* minus */ [["path", { d: "M5 12h14" }]],
  section: /* section */ [
    ["path", { d: "M16 5a4 3 0 0 0-8 0c0 4 8 3 8 7a4 3 0 0 1-8 0" }],
    ["path", { d: "M8 19a4 3 0 0 0 8 0c0-4-8-3-8-7a4 3 0 0 1 8 0" }],
  ],
  headerFooter: /* panel-top */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 9h18" }],
  ],
  fields: /* braces */ [
    ["path", { d: "M8 3H7a2 2 0 0 0-2 2v5a2 2 0 0 1-2 2 2 2 0 0 1 2 2v5c0 1.1.9 2 2 2h1" }],
    ["path", { d: "M16 21h1a2 2 0 0 0 2-2v-5c0-1.1.9-2 2-2a2 2 0 0 1-2-2V5a2 2 0 0 0-2-2h-1" }],
  ],
  navigate: /* search */ [
    ["path", { d: "m21 21-4.34-4.34" }],
    ["circle", { cx: "11", cy: "11", r: "8" }],
  ],
  notes: /* notebook-text */ [
    ["path", { d: "M2 6h4" }],
    ["path", { d: "M2 10h4" }],
    ["path", { d: "M2 14h4" }],
    ["path", { d: "M2 18h4" }],
    ["rect", { width: "16", height: "20", x: "4", y: "2", rx: "2" }],
    ["path", { d: "M9.5 8h5" }],
    ["path", { d: "M9.5 12H16" }],
    ["path", { d: "M9.5 16H14" }],
  ],
  controls: /* text-cursor-input */ [
    ["path", { d: "M12 20h-1a2 2 0 0 1-2-2 2 2 0 0 1-2 2H6" }],
    ["path", { d: "M13 8h7a2 2 0 0 1 2 2v4a2 2 0 0 1-2 2h-7" }],
    ["path", { d: "M5 16H4a2 2 0 0 1-2-2v-4a2 2 0 0 1 2-2h1" }],
    ["path", { d: "M6 4h1a2 2 0 0 1 2 2 2 2 0 0 1 2-2h1" }],
    ["path", { d: "M9 6v12" }],
  ],
  rowAbove: /* between-horizontal-start */ [
    ["rect", { width: "13", height: "7", x: "8", y: "3", rx: "1" }],
    ["path", { d: "m2 9 3 3-3 3" }],
    ["rect", { width: "13", height: "7", x: "8", y: "14", rx: "1" }],
  ],
  rowBelow: /* between-horizontal-end */ [
    ["rect", { width: "13", height: "7", x: "3", y: "3", rx: "1" }],
    ["path", { d: "m22 15-3-3 3-3" }],
    ["rect", { width: "13", height: "7", x: "3", y: "14", rx: "1" }],
  ],
  columnLeft: /* between-vertical-start */ [
    ["rect", { width: "7", height: "13", x: "3", y: "8", rx: "1" }],
    ["path", { d: "m15 2-3 3-3-3" }],
    ["rect", { width: "7", height: "13", x: "14", y: "8", rx: "1" }],
  ],
  columnRight: /* between-vertical-end */ [
    ["rect", { width: "7", height: "13", x: "3", y: "3", rx: "1" }],
    ["path", { d: "m9 22 3-3 3 3" }],
    ["rect", { width: "7", height: "13", x: "14", y: "3", rx: "1" }],
  ],
  deleteRows: /* rows-2 */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 12h18" }],
  ],
  deleteColumns: /* columns-2 */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M12 3v18" }],
  ],
  deleteTable: /* trash-2 */ [
    ["path", { d: "M10 11v6" }],
    ["path", { d: "M14 11v6" }],
    ["path", { d: "M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6" }],
    ["path", { d: "M3 6h18" }],
    ["path", { d: "M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" }],
  ],
  mergeCells: /* table-cells-merge */ [
    ["path", { d: "M12 21v-6" }],
    ["path", { d: "M12 9V3" }],
    ["path", { d: "M3 15h18" }],
    ["path", { d: "M3 9h18" }],
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
  ],
  splitCell: /* table-cells-split */ [
    ["path", { d: "M12 15V9" }],
    ["path", { d: "M3 15h18" }],
    ["path", { d: "M3 9h18" }],
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
  ],
  cellBorders: /* grid-3x3 */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 9h18" }],
    ["path", { d: "M3 15h18" }],
    ["path", { d: "M9 3v18" }],
    ["path", { d: "M15 3v18" }],
  ],
  textDirection: /* arrow-down-wide-narrow */ [
    ["path", { d: "m3 16 4 4 4-4" }],
    ["path", { d: "M7 20V4" }],
    ["path", { d: "M11 4h10" }],
    ["path", { d: "M11 8h7" }],
    ["path", { d: "M11 12h4" }],
  ],
  cellMargins: /* square-dashed */ [
    ["path", { d: "M5 3a2 2 0 0 0-2 2" }],
    ["path", { d: "M19 3a2 2 0 0 1 2 2" }],
    ["path", { d: "M21 19a2 2 0 0 1-2 2" }],
    ["path", { d: "M5 21a2 2 0 0 1-2-2" }],
    ["path", { d: "M9 3h1" }],
    ["path", { d: "M9 21h1" }],
    ["path", { d: "M14 3h1" }],
    ["path", { d: "M14 21h1" }],
    ["path", { d: "M3 9v1" }],
    ["path", { d: "M21 9v1" }],
    ["path", { d: "M3 14v1" }],
    ["path", { d: "M21 14v1" }],
  ],
  autoFit: /* fold-horizontal */ [
    ["path", { d: "M2 12h6" }],
    ["path", { d: "M22 12h-6" }],
    ["path", { d: "M12 2v2" }],
    ["path", { d: "M12 8v2" }],
    ["path", { d: "M12 14v2" }],
    ["path", { d: "M12 20v2" }],
    ["path", { d: "m19 9-3 3 3 3" }],
    ["path", { d: "m5 15 3-3-3-3" }],
  ],
  distributeRows: /* align-vertical-space-around */ [
    ["rect", { width: "10", height: "6", x: "7", y: "9", rx: "2" }],
    ["path", { d: "M22 20H2" }],
    ["path", { d: "M22 4H2" }],
  ],
  distributeColumns: /* align-horizontal-space-around */ [
    ["rect", { width: "6", height: "10", x: "9", y: "7", rx: "2" }],
    ["path", { d: "M4 22V2" }],
    ["path", { d: "M20 22V2" }],
  ],
  tableProperties: /* table-2 */ [
    [
      "path",
      {
        d: "M9 3H5a2 2 0 0 0-2 2v4m6-6h10a2 2 0 0 1 2 2v4M9 3v18m0 0h10a2 2 0 0 0 2-2V9M9 21H5a2 2 0 0 1-2-2V9m0 0h18",
      },
    ],
  ],
  columnWidth: /* move-horizontal */ [
    ["path", { d: "m18 8 4 4-4 4" }],
    ["path", { d: "M2 12h20" }],
    ["path", { d: "m6 8-4 4 4 4" }],
  ],
  headerRow: /* table-properties */ [
    ["path", { d: "M15 3v18" }],
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M21 9H3" }],
    ["path", { d: "M21 15H3" }],
  ],
  lineNumbers: /* list-ordered */ [
    ["path", { d: "M10 12h11" }],
    ["path", { d: "M10 18h11" }],
    ["path", { d: "M10 6h11" }],
    ["path", { d: "M4 10h2" }],
    ["path", { d: "M4 6h1v4" }],
    ["path", { d: "M6 18H4c0-1 2-2 2-3s-1-1.5-2-1" }],
  ],
  shading: /* paint-roller */ [
    ["rect", { width: "16", height: "6", x: "2", y: "2", rx: "2" }],
    ["path", { d: "M10 16v-2a2 2 0 0 1 2-2h8a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2" }],
    ["rect", { width: "4", height: "6", x: "8", y: "16", rx: "1" }],
  ],
  borders: /* square-dashed-bottom */ [
    ["path", { d: "M5 21a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2" }],
    ["path", { d: "M9 21h1" }],
    ["path", { d: "M14 21h1" }],
  ],
  watermark: /* stamp */ [
    ["path", { d: "M14 13V8.5C14 7 15 7 15 5a3 3 0 0 0-6 0c0 2 1 2 1 3.5V13" }],
    [
      "path",
      {
        d: "M20 15.5a2.5 2.5 0 0 0-2.5-2.5h-11A2.5 2.5 0 0 0 4 15.5V17a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1z",
      },
    ],
    ["path", { d: "M5 22h14" }],
  ],
  pageColor: /* paint-bucket */ [
    ["path", { d: "m19 11-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11Z" }],
    ["path", { d: "m5 2 5 5" }],
    ["path", { d: "M2 13h15" }],
    ["path", { d: "M22 20a2 2 0 1 1-4 0c0-1.6 1.7-2.4 2-4 .3 1.6 2 2.4 2 4Z" }],
  ],
  pageBorders: /* square */ [["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }]],
  pageSetup: /* file-cog */ [
    [
      "path",
      { d: "M15 8a1 1 0 0 1-1-1V2a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8z" },
    ],
    ["path", { d: "M20 8v12a2 2 0 0 1-2 2h-4.182" }],
    ["path", { d: "m3.305 19.53.923-.382" }],
    ["path", { d: "M4 10.592V4a2 2 0 0 1 2-2h8" }],
    ["path", { d: "m4.228 16.852-.924-.383" }],
    ["path", { d: "m5.852 15.228-.383-.923" }],
    ["path", { d: "m5.852 20.772-.383.924" }],
    ["path", { d: "m8.148 15.228.383-.923" }],
    ["path", { d: "m8.53 21.696-.382-.924" }],
    ["path", { d: "m9.773 16.852.922-.383" }],
    ["path", { d: "m9.773 19.148.922.383" }],
    ["circle", { cx: "7", cy: "18", r: "3" }],
  ],
  controlProperties: /* settings-2 */ [
    ["path", { d: "M14 17H5" }],
    ["path", { d: "M19 7h-9" }],
    ["circle", { cx: "17", cy: "17", r: "3" }],
    ["circle", { cx: "7", cy: "7", r: "3" }],
  ],
  shapeStyles: /* a filled square and an outlined one */ [
    ["rect", { x: "3", y: "3", width: "10", height: "10", rx: "1", fill: "currentColor" }],
    ["rect", { x: "11", y: "11", width: "10", height: "10", rx: "1" }],
  ],
  shapeFill: /* paint-bucket */ [
    ["path", { d: "m19 11-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11Z" }],
    ["path", { d: "m5 2 5 5" }],
    ["path", { d: "M2 13h15" }],
    ["path", { d: "M22 20a2 2 0 1 1-4 0c0-1.6 1.7-2.4 2-4 .3 1.6 2 2.4 2 4Z" }],
  ],
  shapeGradient: /* a square shaded from one side */ [
    ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "2" }],
    ["path", { d: "M7 3v18M11 3v18", strokeOpacity: "0.4" }],
    ["path", { d: "M15 3v18M19 3v18" }],
  ],
  shapeEffects: /* a square with its shadow */ [
    ["rect", { x: "3", y: "3", width: "14", height: "14", rx: "2" }],
    ["path", { d: "M21 8v11a2 2 0 0 1-2 2H8", strokeWidth: "3", strokeOpacity: "0.5" }],
  ],
  shapeOutline: /* pen-line */ [
    ["path", { d: "M12 20h9" }],
    ["path", { d: "M16.4 3.6a2 2 0 0 1 2.9 2.9L7 18.8l-4 1 1-4Z" }],
  ],
  outlineWeight: /* lines of three weights */ [
    ["path", { d: "M3 6h18", strokeWidth: "1" }],
    ["path", { d: "M3 12h18", strokeWidth: "2" }],
    ["path", { d: "M3 18h18", strokeWidth: "3.5" }],
  ],
  outlineDashes: /* dashed lines */ [
    ["path", { d: "M3 7h4m4 0h4m4 0h2" }],
    ["path", { d: "M3 13h2m3 0h2m3 0h2m3 0h2" }],
    ["path", { d: "M3 19h7m4 0h7" }],
  ],
  outlineArrows: /* move-right */ [
    ["path", { d: "M3 12h18" }],
    ["path", { d: "m15 6 6 6-6 6" }],
  ],
  shapes: /* shapes: a triangle, a square, a circle */ [
    [
      "path",
      {
        d: "M8.3 10a.7.7 0 0 1-.626-1.079L11.4 3a.7.7 0 0 1 1.198-.043L16.3 8.9a.7.7 0 0 1-.572 1.1Z",
      },
    ],
    ["rect", { x: "3", y: "14", width: "7", height: "7", rx: "1" }],
    ["circle", { cx: "17.5", cy: "17.5", r: "3.5" }],
  ],
  textBox: /* text-cursor-input-ish: a box with lines */ [
    ["rect", { width: "18", height: "14", x: "3", y: "5", rx: "1" }],
    ["path", { d: "M7 10h10" }],
    ["path", { d: "M7 14h6" }],
  ],
  wrapText: /* wrap-text */ [
    ["path", { d: "M3 6h18" }],
    ["path", { d: "M3 12h15a3 3 0 1 1 0 6h-4" }],
    ["path", { d: "m16 16-2 2 2 2" }],
    ["path", { d: "M3 18h7" }],
  ],
  autoFormat: /* zap */ [
    [
      "path",
      {
        d: "M4 14a1 1 0 0 1-.78-1.63l9.9-10.2a.5.5 0 0 1 .86.46l-1.92 6.02A1 1 0 0 0 13 10h7a1 1 0 0 1 .78 1.63l-9.9 10.2a.5.5 0 0 1-.86-.46l1.92-6.02A1 1 0 0 0 11 14z",
      },
    ],
  ],
  layoutOptions: /* wrap-text */ [
    ["path", { d: "M3 6h18" }],
    ["path", { d: "M3 12h15a3 3 0 1 1 0 6h-4" }],
    ["path", { d: "m16 16-2 2 2 2" }],
    ["path", { d: "M3 18h7" }],
  ],
  position: /* layout-dashboard-ish: a box placed in a page */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["rect", { width: "7", height: "6", x: "6", y: "6" }],
  ],
  editChartData: /* sheet */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 9h18" }],
    ["path", { d: "M3 15h18" }],
    ["path", { d: "M9 9v12" }],
    ["path", { d: "M15 9v12" }],
  ],
  objectSize: /* scaling */ [
    ["path", { d: "M21 3 9 15" }],
    ["path", { d: "M12 3H3v18h18v-9" }],
    ["path", { d: "M16 3h5v5" }],
  ],
  bringForward: /* bring-to-front */ [
    ["rect", { x: "8", y: "8", width: "8", height: "8", rx: "2" }],
    ["path", { d: "M4 10a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2" }],
    ["path", { d: "M14 20a2 2 0 0 0 2 2h4a2 2 0 0 0 2-2v-4a2 2 0 0 0-2-2" }],
  ],
  sendBackward: /* send-to-back */ [
    ["rect", { x: "14", y: "14", width: "8", height: "8", rx: "2" }],
    ["rect", { x: "2", y: "2", width: "8", height: "8", rx: "2" }],
    ["path", { d: "M7 14v1a2 2 0 0 0 2 2h1" }],
    ["path", { d: "M14 7h1a2 2 0 0 1 2 2v1" }],
  ],
  alignObject: /* align-horizontal-justify-start */ [
    ["rect", { width: "6", height: "14", x: "6", y: "5", rx: "2" }],
    ["rect", { width: "6", height: "10", x: "16", y: "7", rx: "2" }],
    ["path", { d: "M2 2v20" }],
  ],
  crop: /* crop */ [
    ["path", { d: "M6 2v14a2 2 0 0 0 2 2h14" }],
    ["path", { d: "M18 22V8a2 2 0 0 0-2-2H2" }],
  ],
  footnote: /* panel-bottom */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M3 15h18" }],
  ],
  endnote: /* list-end */ [
    ["path", { d: "M16 5H3" }],
    ["path", { d: "M16 12H3" }],
    ["path", { d: "M9 19H3" }],
    ["path", { d: "m16 16-3 3 3 3" }],
    ["path", { d: "M21 5v12a2 2 0 0 1-2 2h-6" }],
  ],
  goToNote: /* corner-down-right */ [
    ["path", { d: "m15 10 5 5-5 5" }],
    ["path", { d: "M4 4v7a4 4 0 0 0 4 4h12" }],
  ],
  noteOptions: /* settings-2 */ [
    ["path", { d: "M14 17H5" }],
    ["path", { d: "M19 7h-9" }],
    ["circle", { cx: "17", cy: "17", r: "3" }],
    ["circle", { cx: "7", cy: "7", r: "3" }],
  ],
  tableOfContents: /* table-of-contents */ [
    ["path", { d: "M16 5H3" }],
    ["path", { d: "M16 12H3" }],
    ["path", { d: "M16 19H3" }],
    ["path", { d: "M21 5h.01" }],
    ["path", { d: "M21 12h.01" }],
    ["path", { d: "M21 19h.01" }],
  ],
  updateFields: /* refresh-cw */ [
    ["path", { d: "M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8" }],
    ["path", { d: "M21 3v5h-5" }],
    ["path", { d: "M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16" }],
    ["path", { d: "M8 16H3v5" }],
  ],
  pageNumber: /* hash */ [
    ["line", { x1: "4", x2: "20", y1: "9", y2: "9" }],
    ["line", { x1: "4", x2: "20", y1: "15", y2: "15" }],
    ["line", { x1: "10", x2: "8", y1: "3", y2: "21" }],
    ["line", { x1: "16", x2: "14", y1: "3", y2: "21" }],
  ],
  caption: /* captions */ [
    ["rect", { width: "18", height: "14", x: "3", y: "5", rx: "2", ry: "2" }],
    ["path", { d: "M7 15h4M15 15h2M7 11h2M13 11h4" }],
  ],
  tableOfFigures: /* list-image-ish: lines beside a picture */ [
    ["rect", { width: "7", height: "7", x: "3", y: "4", rx: "1" }],
    ["path", { d: "M14 6h7" }],
    ["path", { d: "M14 10h7" }],
    ["path", { d: "M3 16h18" }],
    ["path", { d: "M3 20h18" }],
  ],
  equation: /* sigma */ [
    [
      "path",
      {
        d: "M18 7V5a1 1 0 0 0-1-1H6.5a.5.5 0 0 0-.4.8l4.5 6a2 2 0 0 1 0 2.4l-4.5 6a.5.5 0 0 0 .4.8H17a1 1 0 0 0 1-1v-2",
      },
    ],
  ],
  coverPage: /* book-open-ish: a page with a band and a title */ [
    ["rect", { width: "16", height: "20", x: "4", y: "2", rx: "2" }],
    ["path", { d: "M4 8h16" }],
    ["path", { d: "M8 12h8" }],
    ["path", { d: "M8 16h5" }],
  ],
  blankPage: /* file */ [
    ["path", { d: "M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z" }],
    ["path", { d: "M14 2v4a2 2 0 0 0 2 2h4" }],
  ],
  symbol: /* omega */ [
    [
      "path",
      {
        d: "M3 20h4.5a.5.5 0 0 0 .5-.5v-.282a.52.52 0 0 0-.247-.437 8 8 0 1 1 8.494-.001.52.52 0 0 0-.247.438v.282a.5.5 0 0 0 .5.5H21",
      },
    ],
  ],
  date: /* calendar */ [
    ["path", { d: "M8 2v3" }],
    ["path", { d: "M16 2v3" }],
    ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "2" }],
    ["path", { d: "M3 9h18" }],
  ],
  hyphenation: /* wrap-text */ [
    ["path", { d: "m16 16-3 3 3 3" }],
    ["path", { d: "M3 12h14.5a1 1 0 0 1 0 7H13" }],
    ["path", { d: "M3 19h6" }],
    ["path", { d: "M3 5h18" }],
  ],
  spelling: /* spell-check */ [
    ["path", { d: "m6 16 6-12 6 12" }],
    ["path", { d: "M8 12h8" }],
    ["path", { d: "m16 20 2 2 4-4" }],
  ],
  keyboardShortcuts: /* keyboard */ [
    ["path", { d: "M10 8h.01" }],
    ["path", { d: "M12 12h.01" }],
    ["path", { d: "M14 8h.01" }],
    ["path", { d: "M16 12h.01" }],
    ["path", { d: "M18 8h.01" }],
    ["path", { d: "M6 8h.01" }],
    ["path", { d: "M7 16h10" }],
    ["path", { d: "M8 12h.01" }],
    ["rect", { width: "20", height: "16", x: "2", y: "4", rx: "2" }],
  ],
  language: /* languages */ [
    ["path", { d: "m5 8 6 6" }],
    ["path", { d: "m4 14 6-6 2-3" }],
    ["path", { d: "M2 5h12" }],
    ["path", { d: "M7 2h1" }],
    ["path", { d: "m22 22-5-10-5 10" }],
    ["path", { d: "M14 18h6" }],
  ],
  dateTime: /* calendar */ [
    ["path", { d: "M8 2v3" }],
    ["path", { d: "M16 2v3" }],
    ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "2" }],
    ["path", { d: "M3 9h18" }],
  ],
  crossReference: /* bookmark */ [
    [
      "path",
      {
        d: "M17 3a2 2 0 0 1 2 2v15a1 1 0 0 1-1.496.868l-4.512-2.578a2 2 0 0 0-1.984 0l-4.512 2.578A1 1 0 0 1 5 20V5a2 2 0 0 1 2-2z",
      },
    ],
  ],
  fieldCodes: /* code */ [
    ["path", { d: "m16 18 6-6-6-6" }],
    ["path", { d: "m8 6-6 6 6 6" }],
  ],
  navigationPane: /* panel-left */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M9 3v18" }],
  ],
  rotateLeft: /* rotate-ccw */ [
    ["path", { d: "M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8" }],
    ["path", { d: "M3 3v5h5" }],
  ],
  rotateRight: /* rotate-cw */ [
    ["path", { d: "M21 12a9 9 0 1 1-9-9c2.52 0 4.93 1 6.74 2.74L21 8" }],
    ["path", { d: "M21 3v5h-5" }],
  ],
  superscript: /* superscript */ [
    ["path", { d: "m4 19 8-8" }],
    ["path", { d: "m12 19-8-8" }],
    [
      "path",
      {
        d: "M20 12h-4c0-1.5.442-2 1.5-2.5S20 8.334 20 7.002c0-.472-.17-.93-.484-1.29a2.105 2.105 0 0 0-2.617-.436c-.42.239-.738.614-.899 1.06",
      },
    ],
  ],
  subscript: /* subscript */ [
    ["path", { d: "m4 5 8 8" }],
    ["path", { d: "m12 5-8 8" }],
    [
      "path",
      {
        d: "M20 19h-4c0-1.5.44-2 1.5-2.5S20 15.33 20 14c0-.47-.17-.93-.48-1.29a2.11 2.11 0 0 0-2.62-.44c-.42.24-.74.62-.9 1.07",
      },
    ],
  ],
  clearFormatting: /* eraser */ [
    [
      "path",
      {
        d: "M21 21H8a2 2 0 0 1-1.42-.587l-3.994-3.999a2 2 0 0 1 0-2.828l10-10a2 2 0 0 1 2.829 0l5.999 6a2 2 0 0 1 0 2.828L12.834 21",
      },
    ],
    ["path", { d: "m5.082 11.09 8.828 8.828" }],
  ],
  changeCase: /* case-sensitive */ [
    ["path", { d: "m2 16 4.039-9.69a.5.5 0 0 1 .923 0L11 16" }],
    ["path", { d: "M22 9v7" }],
    ["path", { d: "M3.304 13h6.392" }],
    ["circle", { cx: "18.5", cy: "12.5", r: "3.5" }],
  ],
  growFont: /* a-arrow-up */ [
    ["path", { d: "m14 11 4-4 4 4" }],
    ["path", { d: "M18 16V7" }],
    ["path", { d: "m2 16 4.039-9.69a.5.5 0 0 1 .923 0L11 16" }],
    ["path", { d: "M3.304 13h6.392" }],
  ],
  shrinkFont: /* a-arrow-down */ [
    ["path", { d: "m14 12 4 4 4-4" }],
    ["path", { d: "M18 16V7" }],
    ["path", { d: "m2 16 4.039-9.69a.5.5 0 0 1 .923 0L11 16" }],
    ["path", { d: "M3.304 13h6.392" }],
  ],
  underlineStyle: /* chevron-down */ [["path", { d: "m6 9 6 6 6-6" }]],
  formatPainter: /* paintbrush */ [
    ["path", { d: "m14.622 17.897-10.68-2.913" }],
    [
      "path",
      {
        d: "M18.376 2.622a1 1 0 1 1 3.002 3.002L17.36 9.643a.5.5 0 0 0 0 .707l.944.944a2.41 2.41 0 0 1 0 3.408l-.944.944a.5.5 0 0 1-.707 0L8.354 7.348a.5.5 0 0 1 0-.707l.944-.944a2.41 2.41 0 0 1 3.408 0l.944.944a.5.5 0 0 0 .707 0z",
      },
    ],
    [
      "path",
      {
        d: "M9 8c-1.804 2.71-3.97 3.46-6.583 3.948a.507.507 0 0 0-.302.819l7.32 8.883a1 1 0 0 0 1.185.204C12.735 20.405 16 16.792 16 15",
      },
    ],
  ],
  ruler: /* ruler */ [
    [
      "path",
      {
        d: "M21.3 15.3a2.4 2.4 0 0 1 0 3.4l-2.6 2.6a2.4 2.4 0 0 1-3.4 0L2.7 8.7a2.41 2.41 0 0 1 0-3.4l2.6-2.6a2.41 2.41 0 0 1 3.4 0Z",
      },
    ],
    ["path", { d: "m14.5 12.5 2-2" }],
    ["path", { d: "m11.5 9.5 2-2" }],
    ["path", { d: "m8.5 6.5 2-2" }],
    ["path", { d: "m17.5 15.5 2-2" }],
  ],
  formattingMarks: /* pilcrow */ [
    ["path", { d: "M13 4v16" }],
    ["path", { d: "M17 4v16" }],
    ["path", { d: "M19 4H9.5a4.5 4.5 0 0 0 0 9H13" }],
  ],
  margins: /* foli: a page and its text area */ [
    ["rect", { x: "4", y: "2", width: "16", height: "20", rx: "2" }],
    ["path", { d: "M8 6h8v12H8z" }],
  ],
  orientation: /* foli: a page turning */ [
    ["rect", { x: "3", y: "8", width: "13", height: "13", rx: "2" }],
    ["path", { d: "M8 4h9a4 4 0 0 1 4 4v9" }],
    ["path", { d: "m18 14 3 3 3-3" }],
  ],
  pageSize: /* file */ [
    ["path", { d: "M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z" }],
    ["path", { d: "M14 2v4a2 2 0 0 0 2 2h4" }],
  ],
  columns: /* columns-2 */ [
    ["rect", { width: "18", height: "18", x: "3", y: "3", rx: "2" }],
    ["path", { d: "M12 3v18" }],
  ],
  breaks: /* separator-horizontal */ [
    ["path", { d: "M3 12h18" }],
    ["path", { d: "m8 8 4-4 4 4" }],
    ["path", { d: "m16 16-4 4-4-4" }],
  ],
  fontSettings: /* settings-2 */ [
    ["path", { d: "M14 17H5" }],
    ["path", { d: "M19 7h-9" }],
    ["circle", { cx: "17", cy: "17", r: "3" }],
    ["circle", { cx: "7", cy: "7", r: "3" }],
  ],
  paragraphSettings: /* settings-2 */ [
    ["path", { d: "M14 17H5" }],
    ["path", { d: "M19 7h-9" }],
    ["circle", { cx: "17", cy: "17", r: "3" }],
    ["circle", { cx: "7", cy: "7", r: "3" }],
  ],
  stylesPane: /* settings-2 */ [
    ["path", { d: "M14 17H5" }],
    ["path", { d: "M19 7h-9" }],
    ["circle", { cx: "17", cy: "17", r: "3" }],
    ["circle", { cx: "7", cy: "7", r: "3" }],
  ],
};

/** Foli's own drawings, on the same grid (49). */
const page: Shape = ["rect", { x: "4", y: "2", width: "16", height: "20", rx: "2" }];
const box: Shape = ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "1" }];
const line = (d: string): Shape => ["path", { d }];
/** Two lines of text in a cell: `x` where they start and end, `y` the first one's height. */
const cell = (y: number, long: string, short: string): readonly Shape[] => [
  box,
  line(`M${long.replace("-", ` ${y}H`)}`),
  line(`M${short.replace("-", ` ${y + 3.5}H`)}`),
];
const bubble = line("M20 14a2 2 0 0 1-2 2H8l-4 4V6a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2z");
const DRAWN: Readonly<Record<string, readonly Shape[]>> = {
  save: [
    line("M5 4h11l4 4v11a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1Z"),
    line("M8 4v5h7V4"),
    line("M8 20v-6h8v6"),
  ],
  quickAccessMenu: [line("M7 6h10"), line("m8 12 4 4 4-4")],
  paste: [
    line("M9 4H7a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V6a2 2 0 0 0-2-2h-2"),
    ["rect", { x: "9", y: "2", width: "6", height: "4", rx: "1" }],
    line("M9 11h6"),
    line("M9 15h6"),
  ],
  cut: [
    ["circle", { cx: "6", cy: "18", r: "3" }],
    ["circle", { cx: "18", cy: "18", r: "3" }],
    line("M8 15.8 17 3"),
    line("M16 15.8 7 3"),
  ],
  copy: [
    ["rect", { x: "8", y: "8", width: "13", height: "13", rx: "2" }],
    line("M16 4a1 1 0 0 0-1-1H5a2 2 0 0 0-2 2v10a1 1 0 0 0 1 1"),
  ],
  find: [["circle", { cx: "10.5", cy: "10.5", r: "6.5" }], line("m20 20-4.6-4.6")],
  replace: [line("M3 8h13"), line("m12 4 4 4-4 4"), line("M21 16H8"), line("m12 12-4 4 4 4")],
  selectMenu: [line("M5 3l14 8-6 2-3 6z")],
  bookmark: [line("M6 3v18"), line("M6 4h12l-4 4 4 4H6")],
  header: [page, line("M8 6h8"), line("M4 10h16")],
  footer: [page, line("M8 18h8"), line("M4 14h16")],
  updateTable: [
    line("M4 5h9"),
    line("M4 10h6"),
    line("M4 15h4"),
    line("M20 13a4.5 4.5 0 1 1-1.5-2.6"),
    line("M20 7v4h-4"),
  ],
  wordCount: [
    line("M5 4 4 20"),
    line("M12 4l-1 16"),
    line("M2 9h12"),
    line("M1.5 15h12"),
    line("M18 7v10"),
    line("M16 9l2-2"),
  ],
  deleteComment: [bubble, line("m9.5 7.5 5 5"), line("m14.5 7.5-5 5")],
  previousComment: [bubble, line("M15 10H9"), line("m11.5 7.5-2.5 2.5 2.5 2.5")],
  nextComment: [bubble, line("M9 10h6"), line("m12.5 7.5 2.5 2.5-2.5 2.5")],
  resolveComment: [bubble, line("m9 10 2 2 4-4")],
  showComments: [bubble, line("M8.5 8.500h7"), line("M8.5 11.500h5")],
  // A padlock.
  restrictEditing: [
    ["rect", { x: "4", y: "11", width: "16", height: "11", rx: "2" }],
    line("M8 11V7a4 4 0 0 1 8 0v4"),
  ],
  // A page with its changes listed beside it, and one with a balloon.
  accessibility: [
    ["circle", { cx: "12", cy: "12", r: "10" }],
    ["circle", { cx: "12", cy: "7.5", r: "1" }],
    line("m7 10.5 5 1 5-1"),
    line("M12 11.5v3l-2 4"),
    line("m12 14.5 2 4"),
  ],
  reviewingPane: [
    ["rect", { x: "3", y: "4", width: "18", height: "16", rx: "1" }],
    line("M10 4v16"),
    line("M5 8h3"),
    line("M5 12h3"),
    line("M5 16h3"),
  ],
  showMarkup: [
    ["rect", { x: "3", y: "3", width: "11", height: "18", rx: "1" }],
    line("M6 9h5"),
    line("M6 14h8"),
    ["rect", { x: "17", y: "11", width: "5", height: "6", rx: "1" }],
  ],
  compare: [
    ["rect", { x: "2", y: "4", width: "8", height: "16", rx: "1" }],
    ["rect", { x: "14", y: "4", width: "8", height: "16", rx: "1" }],
    line("M5 9h2"),
    line("M17 9h2"),
    line("M17 13h2"),
  ],
  combine: [
    ["rect", { x: "2", y: "3", width: "7", height: "10", rx: "1" }],
    ["rect", { x: "15", y: "3", width: "7", height: "10", rx: "1" }],
    line("M5.5 13v2a3 3 0 0 0 3 3h7a3 3 0 0 0 3-3v-2"),
    line("M12 18v4"),
  ],
  tableDelete: [box, line("M3 9h18"), line("M9 3v18"), line("m13 13 5 5"), line("m18 13-5 5")],
  altText: [
    ["rect", { x: "3", y: "3", width: "18", height: "11", rx: "1" }],
    line("m6 11 4-4 3 3 2-2 3 3"),
    line("M3 18h18"),
    line("M3 21.500h10"),
  ],
  rotate: [line("M4 20h12L4 10z"), line("M10 6a8 8 0 0 1 9 9"), line("m22 12-3 3-3-3")],
  cellTopLeft: cell(7, "6-15", "6-12"),
  cellCenterLeft: cell(10.25, "6-15", "6-12"),
  cellBottomLeft: cell(13.5, "6-15", "6-12"),
  cellTopCenter: cell(7, "7.5-16.5", "9-15"),
  cellCenter: cell(10.25, "7.5-16.5", "9-15"),
  cellBottomCenter: cell(13.5, "7.5-16.5", "9-15"),
  cellTopRight: cell(7, "9-18", "12-18"),
  cellCenterRight: cell(10.25, "9-18", "12-18"),
  cellBottomRight: cell(13.5, "9-18", "12-18"),
  // Document Formatting (Phase 55).
  themes: [
    ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "1" }],
    line("m7 12 2.500-6L12 12"),
    line("M8 10h3"),
    line("M15 8h3"),
    line("M7 17h2"),
    line("M11 17h2"),
    line("M15 17h2"),
  ],
  styleSets: [
    ["rect", { x: "3", y: "3", width: "18", height: "18", rx: "1" }],
    line("M7 7h6"),
    line("M7 11h10"),
    line("M7 14h10"),
    line("M7 17h7"),
  ],
  themeColors: [
    ["rect", { x: "3", y: "3", width: "8", height: "8", rx: "1", fill: "currentColor" }],
    ["rect", { x: "13", y: "3", width: "8", height: "8", rx: "1" }],
    ["rect", { x: "3", y: "13", width: "8", height: "8", rx: "1" }],
    ["rect", { x: "13", y: "13", width: "8", height: "8", rx: "1", fill: "currentColor" }],
  ],
  themeFonts: [
    line("m3 18 5-13 5 13"),
    line("M5 13h6"),
    ["circle", { cx: "18", cy: "15", r: "3" }],
    line("M21 12v6"),
  ],
  documentSpacing: [
    line("M11 4h10"),
    line("M11 9h10"),
    line("M11 15h10"),
    line("M11 20h10"),
    line("M5 5v14"),
    line("m3 7 2-2 2 2"),
    line("m3 17 2 2 2-2"),
  ],
  setAsDefault: [["circle", { cx: "12", cy: "12", r: "9" }], line("m8 12 3 3 5-6")],
  // Table Layout (Phase 53).
  selectTable: [
    ["path", { d: "M3 10V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v5" }],
    ["path", { d: "M3 9h18" }],
    ["path", { d: "M9 3v6" }],
    ["path", { d: "M15 3v6" }],
    ["path", { d: "M12 13v8l2.5-2.5H18z" }],
  ],
  gridlines: [
    ["path", { d: "M4 4h.01M8 4h.01M12 4h.01M16 4h.01M20 4h.01" }],
    ["path", { d: "M4 12h.01M8 12h.01M12 12h.01M16 12h.01M20 12h.01" }],
    ["path", { d: "M4 20h.01M8 20h.01M12 20h.01M16 20h.01M20 20h.01" }],
    ["path", { d: "M4 8h.01M12 8h.01M20 8h.01" }],
    ["path", { d: "M4 16h.01M12 16h.01M20 16h.01" }],
  ],
  drawTable: [
    ["path", { d: "M11 20H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h13a2 2 0 0 1 2 2v4" }],
    ["path", { d: "M3 9h17" }],
    ["path", { d: "M10 3v17" }],
    ["path", { d: "m14 20 .8-3.2 5-5a1.4 1.4 0 0 1 2 2l-5 5z" }],
  ],
  eraser: [
    [
      "path",
      { d: "m8 20-4.4-4.4a2 2 0 0 1 0-2.8l8.2-8.2a2 2 0 0 1 2.8 0l5 5a2 2 0 0 1 0 2.8L12.4 20z" },
    ],
    ["path", { d: "m7.5 9 7.5 7.5" }],
    ["path", { d: "M8 20h13" }],
  ],
  splitCells: [
    ["path", { d: "M5 3h14a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z" }],
    ["path", { d: "M12 3v18" }],
    ["path", { d: "M3 12h3M9 12h.01M15 12h.01M18 12h3" }],
  ],
  splitTable: [
    ["path", { d: "M3 9V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v4z" }],
    ["path", { d: "M3 15h18v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z" }],
    ["path", { d: "M12 3v6M12 15v6" }],
  ],
  insertCells: [
    ["path", { d: "M3 5h8v6H3z" }],
    ["path", { d: "M3 15h8v6H3z" }],
    ["path", { d: "M15 8h6" }],
    ["path", { d: "M18 5v6" }],
    ["path", { d: "M15 18h6" }],
  ],
  deleteCells: [
    ["path", { d: "M3 5h8v6H3z" }],
    ["path", { d: "M3 15h8v6H3z" }],
    ["path", { d: "m15.5 5.5 5 5" }],
    ["path", { d: "m20.5 5.5-5 5" }],
    ["path", { d: "M15 18h6" }],
  ],
  sort: [
    ["path", { d: "M4 10 7 3l3 7" }],
    ["path", { d: "M5 8h4" }],
    ["path", { d: "M4 14h6l-6 7h6" }],
    ["path", { d: "M17 4v16" }],
    ["path", { d: "m13.5 16.5 3.5 3.5 3.5-3.5" }],
  ],
  tableToText: [
    ["path", { d: "M3 4h9v7H3z" }],
    ["path", { d: "M3 7.5h9M7.5 4v7" }],
    ["path", { d: "M16 5h5M16 9h5" }],
    ["path", { d: "M3 15h18M3 19h12" }],
  ],
  textToTable: [
    ["path", { d: "M3 5h18M3 9h9" }],
    ["path", { d: "M12 13h9v8h-9z" }],
    ["path", { d: "M12 17h9M16.5 13v8" }],
    ["path", { d: "M3 14h5M3 18h5" }],
  ],
  formula: [
    ["path", { d: "M9 20c-2.5 0-2.5-2-2-5l1.5-7C9 5 10 4 12.5 4" }],
    ["path", { d: "M6 11h6" }],
    ["path", { d: "m14 13 6 7" }],
    ["path", { d: "m20 13-6 7" }],
  ],
};

const icon = (shapes: readonly Shape[]): ReactElement =>
  createElement(
    "svg",
    {
      viewBox: "0 0 24 24",
      width: 16,
      height: 16,
      fill: "none",
      stroke: "currentColor",
      strokeWidth: 2,
      strokeLinecap: "round",
      strokeLinejoin: "round",
      "aria-hidden": true,
      focusable: false,
      className: "foli-toolbar-icon",
    },
    ...shapes.map(([tag, attrs], i) => createElement(tag, { key: i, ...attrs })),
  );

/**
 * An SVG icon for each built-in toolbar item, by the item's `key` (`align-start`…): what
 * `wordRibbonTabs` draws. Give one to an item of your own: `{ ...toolbarItems.bold, icon:
 * toolbarIcons.bold }`. Drawn in `currentColor`, 16 px (`.foli-toolbar-icon`; CSS sizes it).
 */
/** The View tab's views (37.6), drawn with icons above: notebook, page, panel, list, frame. */
const ALIASES: Readonly<Record<string, string>> = {
  readMode: "notes",
  printLayout: "blankPage",
  webLayout: "headerFooter",
  outlineView: "bulletList",
  focusMode: "cellMargins",
  updateFigures: "updateTable",
};

export const toolbarIcons: Readonly<Record<string, ReactElement>> = Object.fromEntries([
  ...Object.entries(SHAPES).map(([key, shapes]) => [key, icon(shapes)]),
  ...Object.entries(DRAWN).map(([key, shapes]) => [key, icon(shapes)]),
  ...Object.entries(ALIASES).map(([key, of]) => [key, icon(SHAPES[of] ?? DRAWN[of] ?? [])]),
]);
