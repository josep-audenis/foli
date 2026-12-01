---
"@folijs/core": patch
---

`setShapeAdjust` refuses an adjust value the shape's preset does not have, and writes the
preset's other values at their defaults (`PRESET_ADJUSTS`, `shapeAdjustNames`): Word could not
open a shape that named an unknown value, or gave one of a preset's several and not the others.
