# @artiwright/fonts

Fonts that match the metrics of common Office fonts, so text rendered by `@artiwright/render` wraps
where PowerPoint wraps it. Carlito, Liberation and Figtree are under the SIL Open Font License 1.1 and Caladea under
the Apache License 2.0 (see `licenses/`); the package code is Apache-2.0.

| Bundled | Stands in for | Source |
|---|---|---|
| Carlito | Calibri, Calibri Light | https://github.com/google/fonts/tree/main/ofl/carlito |
| Caladea 1.002 | Cambria | crosextrafonts-20130214 (the metric-compatible release LibreOffice bundles; the Google Fonts redesign is narrower and does not match) |
| Liberation Sans | Arial, Helvetica | liberation-fonts-ttf-2.1.5, https://github.com/liberationfonts/liberation-fonts |
| Liberation Serif | Times New Roman | same |
| Liberation Mono | Courier New | same |

Carlito has no Light weight; Calibri Light is drawn with Carlito Regular.

Office fonts with no metric-compatible match, such as Aptos (Office's default since 2023), have their widths
recorded in `metrics-data.ts`: text wraps where PowerPoint wraps it, and each line is drawn with a stand-in squeezed
or stretched to those widths. Aptos is drawn with Figtree, which looks like it and is close to its widths (about 92
to 99% of them); other fonts with Liberation.

| Stand-in | Drawn for | Source |
|---|---|---|
| Figtree (variable, every weight) | Aptos, Aptos Display and the other Aptos weights | https://github.com/google/fonts/tree/main/ofl/figtree |

## Checksums (SHA-256)

```
74eda4fc5ffba0d8dc4aa76d41499f5ab76168d9ed6141c6417064c6244db9b6  Caladea-Bold.ttf
f47a35ad6cd0efa9914d93f9d03c93e30c55da43674bccfabac73b3c0d522c01  Caladea-BoldItalic.ttf
9c968bf60ba1e851cdfea77c71e3540c57792f77482dd241acc29d1425569c4e  Caladea-Italic.ttf
d2f6cad33f191e65b68bd74e6d4f7708080a41b32db635866109df3090265d91  Caladea-Regular.ttf
bb5d20f79b82599ec72983597437373a80f2d2085fa91fc144fd74e876a594db  Carlito-Bold.ttf
b32928186c119599e03ca6a1ffc680fdcb7fac95772f4b95d989cf6cd3861517  Carlito-BoldItalic.ttf
0b019225e58d702bfedcbd35c21696769f8ee115cb6343f84c2f240312450d1c  Carlito-Italic.ttf
f6418f708baede9789daef5d458c0f53d2a888af9820e8062934e504fedc6595  Carlito-Regular.ttf
94dec1f18b9275d69e8b4a91b6514bdc18199048347e1c36e1285b11b0b87653  Figtree-Italic-Variable.ttf
26ad3db9b31ff7dde67a91ff515d022d2f495cd506590699cf264f0bfe6fb714  Figtree-Variable.ttf
bd62a0672d0b9b6710b01df434c80ad54fa5f0835207eb7b17b7a761463067bb  LiberationMono-Bold.ttf
79451f3c09fe25116098853b7a2ca6e2436220ccc11af022979adbcf195be130  LiberationMono-BoldItalic.ttf
605c01c711b44480a7508d349dfbf3264e81fa43d69e61cfa7d10b86e764c4d1  LiberationMono-Italic.ttf
f2b83c763e8afd21709333370bed4774337fae82267937e2b5aea7e2fbd922c1  LiberationMono-Regular.ttf
788abee4c806d660e8aee46689dd8540cd4bb98da03dcc9d171ce3efd99a9173  LiberationSans-Bold.ttf
698da70fc191cc5f33ad4d6d3fe830fe4624b898ea2e3169955928b7c491f1ee  LiberationSans-BoldItalic.ttf
e5bae5c4cde31f22142753855f4f8fb86da6ff39955ed3c0a11248b0d16948b0  LiberationSans-Italic.ttf
76d04c18ea243f426b7de1f3ad208e927008f961dc5945e5aad352d0dfde8ee8  LiberationSans-Regular.ttf
d754ba427cfe0bca54ae052384baa8f842da5bd6550ad4da024ac441e7a7d5ce  LiberationSerif-Bold.ttf
f17db8af71e24d2066b587546021d4f0b296be389512b658dec3c09affeb11a7  LiberationSerif-BoldItalic.ttf
0e3dea9f8d613e006ccfa62201f33e265d19167bd0907725c3e145368b04fc2e  LiberationSerif-Italic.ttf
058ea80864aef09a23f45cbec2bb5400bc3dfbdea01c3f10538a21fcb497fb74  LiberationSerif-Regular.ttf
```

## Metric check

Widths of the same strings measured against the Office fonts (Calibri, Cambria from PowerPoint for
Mac; Arial, Times New Roman, Courier New from macOS) match to within 0.02%. The renderer's tests pin
these widths so a font swap that breaks compatibility fails CI.

## Other Office fonts

For any other family, the renderer looks in this order:

1. **Fonts embedded in the deck** (`ppt/fonts/*.fntdata`, Embedded OpenType, XOR-obfuscated or plain;
   MicroType Express compressed data is skipped).
2. **Installed fonts**: the system's, folders listed in `ARTIWRIGHT_FONT_DIRS` (path-delimited), and
   the fonts Office installs for itself (on macOS, inside the app bundles and the cloud-font cache).
   Set `ARTIWRIGHT_OFFICE_FONTS=0` to leave Office's own folders out. Fonts are used where they are
   and never copied.
3. **Recorded metrics** (`src/metrics-data.ts`): advance widths of 217 Latin code points and the
   Windows ascent and descent of 195 Office and theme font families (Aptos, Century Gothic, Gill Sans
   MT, Segoe UI, Tw Cen MT, Garamond…). A Liberation family of the same look draws the text, squeezed
   or stretched to the recorded widths, so lines break where Office breaks them. Kerning pairs are not
   recorded: fonts that kern heavily land within about 1%. Only numbers are recorded, no outlines.
   `scripts/font-metrics.mjs` regenerates the file from the fonts installed on a machine with Office.
4. Liberation Sans, reported by lint as `font/substituted`.
