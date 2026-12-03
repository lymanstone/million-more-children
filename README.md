# A Million More Children — web edition

An interactive, scroll-driven web version of the Institute for Family Studies report
*A Million More Children: A Policy Agenda to Close the Fertility Gap* (January 2027).

Readers move from the problem to the solutions:

1. **The problem**: the Executive Summary and Introduction reveal on scroll, with the report's figures redrawn as interactive charts. Hover or tap a chart to see exact values; click a legend entry to hide or show a series.
2. **Objections**: a button opens the list of common objections; each one expands to the full response and its figure.
3. **The solutions**: the five big fixes and twenty-five small fixes. A big fix opens to its section headings, each of which expands. A small fix opens to the full section. The small fixes are grouped by theme.
4. **Conclusion**, plus the Appendix on Methods and all 244 notes. Footnote numbers show their note on hover or tap.

All text comes from the report. Charts are rebuilt from the figure workbook's data.

## Before launch

The page currently carries `<meta name="robots" content="noindex, nofollow">` so search engines don't list it before the
report's release. At launch, delete that line from `_build/template.html`, rebuild, and re-upload `index.html`.

## Publish on GitHub Pages

The site is static: `index.html` plus the `assets/` folder.

1. Create a repository and upload the contents of this folder (`index.html`, `assets/`, `README.md`). The `_build/` folder is optional; see below.
2. In the repository, go to **Settings → Pages**, choose **Deploy from a branch**, and select `main` and `/ (root)`.
3. The page is published at `https://<your-account>.github.io/<repository>/`.

The page loads two things from the web: the Lato and Playfair Display fonts (Google Fonts) and the ECharts charting library
(`cdn.jsdelivr.net/npm/echarts@5.5.1`). If ECharts can't load, each figure falls back to the report's original image.

## Deep links

Every section has a link target. A link opens the section, including any collapsed parent sections:

- `#objection-1` … `#objection-12`
- `#fix-unaffordability-with-american-birthday-accounts`, `#fix-marriage-penalties-with-the-marriage-neutrality-act`,
  `#fix-intergenerational-transfers-with-a-parental-dividend`, `#fix-housing-with-the-bedrooms-now-act`,
  `#fix-congressional-budgeting-with-family-impact-scoring`
- `#small-fix-1` … `#small-fix-25`
- `#figure-1` … `#figure-50`, `#note-1` … `#note-244`

## Rebuilding after the report changes

`_build/build.py` regenerates `index.html`, `assets/js/figures-data.js`, and `assets/img/` from the two source files in the
parent project folder:

- `A_Million_More_Babies_Final_reviewed.docx` (text, tables, notes, figure order; tracked changes read as accepted)
- `Pronatal Policy Rep Figures v1.xlsx` (chart data, colors, and labels)

```
pip install lxml pillow openpyxl
python _build/build.py
```

Hand-written files, which the build leaves alone: `assets/css/site.css`, `assets/js/site.js`, `assets/js/charts.js`,
and `_build/template.html`.

Figure titles, subtitles, and sources come from the workbook, which is the source of truth for figure text. Keep the
report's figure images in sync with it; the build copies them in as the no-JavaScript fallbacks.
