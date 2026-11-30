---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": minor
"@folijs/react": minor
---

Shape Format's gradients and shadows (42.12): a shape's outer shadow (`shadow`, schema 17,
adopted from what an earlier release kept), `setShapeLook` with `gradient` and `shadow`, and
`gradientVariation` for Word's light and dark variations. `@folijs/docx` reads and writes a
shape's own `a:outerShdw` (its other effects kept); `@folijs/view` draws it under the shape;
`@folijs/react` adds `toolbarItems.shapeGradient` (Shape Fill ▸ Gradient) and `shapeEffects`
(Shape Effects ▸ Shadow), and action menu headings.
