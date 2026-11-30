---
"@folijs/docx": patch
---

A tracked page setup change (`w:sectPrChange`) writes off what the change turned on, as Word does: `w:orient="portrait"`, `w:lnNumType w:countBy="0"`, page borders of `none`. Before, Reject All in Word left a landscape orientation, line numbers or page borders in place, and line numbers or borders alone showed no revision. Page borders of `none` in a recorded setup are read back as none.
