<h1 align="center">off-latex</h1>

<p align="center">
  An offline LaTeX editor for IEEE conference papers, in a single HTML file.<br>
  No install, no server, no network.
</p>

<p align="center">
  <img src="docs/screenshot.png" alt="LaTeX source on the left, live two-column IEEE preview on the right" width="820">
</p>

## Quick start

Download the repository and double-click `index.html`. That's it.

The template, bibliography and example figure are embedded in the page, so the file works on its own in Chrome, Edge, Firefox or Safari, with Wi-Fi off.

## Features

- **Live preview**: a paginated, two-column `ieeeconf` page that updates as you type
- **Math, figures, tables, footnotes and cross-references** rendered in the browser
- **BibTeX**: add entries under *Add Bib* and they are formatted in IEEE style
- **Your files stay local**: load a `.tex`, `.bib`, images or a whole folder; save back to disk with `Ctrl/Cmd + S`
- **PDF export** through the browser's print dialog
- **Dark theme** and a distraction-free *Room* mode

## Files

| File | Purpose |
| --- | --- |
| `index.html` | The editor |
| `root.tex` | Paper source |
| `bibtex-file.bib` | Bibliography database (empty to start) |
| `example-figure.png` | Figure used by the template |
| `ieeeconf.cls` | IEEE conference class, for compiling with LaTeX |

## Compiling the final paper

The preview is a fast approximation of LaTeX, not a TeX engine. For the camera-ready PDF, compile the same files:

```sh
pdflatex root
bibtex   root
pdflatex root
pdflatex root
```

Or upload the folder to Overleaf or PaperPlaza.

## Notes

- Saving in place needs Chrome or Edge. Other browsers save as a download.
- Nothing is uploaded. The page makes no network requests.
