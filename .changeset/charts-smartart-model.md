---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": minor
"@folijs/agent": minor
---

Charts and SmartArt are read (40.1, ADR-0022, schema 16): a `graphic` node, placed as a picture
is (inline or floating, alt text, title), read-only. `@folijs/docx` reads a chart's cached values
from its chart part (type, grouping, title, legend, categories, series, axes, data labels, colors
and fonts from the theme) and SmartArt's cached drawing (`dsp:drawing`: its shapes and their
text), and writes the drawing back as it was read, with only its frame, alt text and title
changed; the chart and diagram parts are never touched, so a graphic is exported with its
original package only (a copy of one is refused until 40.4 gives it parts of its own: Word does
not open two drawings of one chart). Until 40.2 and 40.3 draw them, the view draws each as a placeholder of its
size (its box, border and a chart's title), `role="img"` named by its alt text or title. The agent
reads one as `[chart: …]` or `[SmartArt: …]`. A document holding one needs schema 16.
