# Health Companions

A shared rendering engine for AI agents that produce branded decks, documents and web pages as HTML artifacts. One script tag and a small spec give a live branded preview, plus downloads:

- **PowerPoint** - native and editable (text boxes, bullets, tables, shapes, charts, logos, speaker notes, hyperlinks, branded slide masters), built from the same layout as the preview.
- **PDF** - vector, fonts embedded, word positions taken from the browser layout, so the PDF matches the preview.
- **Word** - native .docx (heading styles, lists, tables, callouts, header logos, page numbers) and a paginated A4 PDF.
- **Web pages** - responsive branded pages (hero, section tabs, KPI cards, timeline, tables, callouts, source lists).

```html
<script src="https://cdn.jsdelivr.net/gh/<owner>/health_companions@<tag>/studio.js"></script>
<script>mmDeck({theme:'<client>/<brand>', title:'...', slides:[...]});</script>
```

`mmDoc` (documents) and `mmPage` (web pages) work the same way. See `SPEC.md`.

## Viewer
Decks open like PowerPoint: a scrollable slide rail, one slide on stage with Previous / Next (arrow keys), Slides / Sorter / Outline views and Present. Documents get a page rail; web pages a Desktop / Tablet / Mobile switch. Every artifact has a Brand switch and a Download button. When the artifact runs inside a sandboxed frame that blocks downloads, the Download button explains how to save the file and export it from there.

## Designer
About 30 named slide layouts (statement, big number, stat row, charts, KPI, compare, matrix, pillars, pyramid, funnel, roadmap, gantt, icon grid, decision, next steps, scorecard, risk map and more), chosen by the shape of the content. Text grows to fill light slides and shrinks to fit full ones. A design check warns about repeated layouts, under-filled slides and small text.

## Layout
| Path | What |
|---|---|
| `studio.js` | Engine (built from `src/studio.src.js`) |
| `SPEC.md` | The spec agents write; paste into each agent's system prompt |
| `RULES.md` | What may never be committed |
| `themes/<client>/<brand>/` | `theme.json` (colours, fonts, logo files), logo and image files, built `theme.js` |
| `fonts/` | Open-licence fonts only (SIL OFL), Latin subset |
| `icons/` | Curated Lucide (ISC) and Phosphor (MIT) icons, loaded only when a spec uses one; licences in `icons/LICENSES.md` |
| `examples/` | Dummy content only |

## Add a brand
1. Create `themes/<client>/<brand>/` with `theme.json` (copy an existing one) and the public logo PNGs it names.
2. Run `python src/build.py <version>` to build `studio.js` and every `theme.js`.
3. Commit, then create a release tag (for example `v1.3.0`). Point the agent's system prompt at the new tag.

Agents pin a tag, so a release never changes an existing agent until its prompt is updated.

Libraries are pinned and loaded on demand from jsDelivr: PptxGenJS 3.12.0, jsPDF 2.5.2, docx 8.5.0.

## Changes
- 1.4.0: layout library, native PowerPoint charts, icons, text fill and grow, design check, slide masters; PowerPoint-style viewer (slide rail, Sorter, Outline, Present, page rail, page widths); fixed brand list; light / dark viewer chrome; neutral theme renamed `agency/default` (alias `default`).
- 1.2.0: slide viewer (Previous / Next, thumbnails, Slide / Grid, Brand switch, Download panel), `mmPage` web pages, markdown links carried into PowerPoint and PDF.
- 1.1.0: download guidance when the host frame blocks downloads.
- 1.0.1: fonts embedded in themes (works when the frame blocks web fonts).
