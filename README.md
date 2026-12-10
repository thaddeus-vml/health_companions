# Health Companions

Shared rendering engine for VML Health's client Brain agents ("Companions") on WPP Open. One script tag and a small spec give a live branded preview plus downloads:

- **PowerPoint** - native and editable (text boxes, bullets, tables, shapes, logos, speaker notes), built from the same layout as the preview.
- **PDF** - vector, fonts embedded, word positions taken from the browser layout, so the PDF matches the preview.
- **Word** - native .docx (heading styles, lists, tables, callouts, header logos, page numbers) and a paginated A4 PDF.

```html
<script src="https://cdn.jsdelivr.net/gh/thaddeus-vml/health_companions@v1.0.0/studio.js"></script>
<script>mmDeck({theme:'abbvie/corporate', title:'...', slides:[...]});</script>
```

## Layout
| Path | What |
|---|---|
| `studio.js` | Engine (built from `src/studio.src.js`) |
| `SPEC.md` | The spec agents write; paste into each agent's system prompt |
| `RULES.md` | What may never be committed |
| `themes/<client>/<brand>/` | `theme.json` (colours, fonts, logo files), logo and image files, built `theme.js` |
| `fonts/` | Open-licence fonts only (SIL OFL), Latin subset |
| `examples/` | Dummy content only |

## Add a brand
1. Create `themes/<client>/<brand>/` with `theme.json` (copy an existing one) and the public logo PNGs it names.
2. Run `python src/build.py <version>` to build `studio.js` and every `theme.js`.
3. Commit, then create a release tag (e.g. `v1.1.0`). Point the agent's system prompt at the new tag.

Agents pin a tag, so a release never changes an existing agent until its prompt is updated.

Libraries are pinned and loaded on demand from jsDelivr: PptxGenJS 3.12.0, jsPDF 2.5.2, docx 8.5.0.

## Changes
- 1.2.0: slide viewer (Previous / Next, thumbnails, Slide / Grid, Brand switch, Download panel), `mmPage` web pages, markdown links carried into PowerPoint and PDF.
- 1.1.0: guidance for WPP Open's blocked downloads.
- 1.0.1: fonts embedded in themes (works when the frame blocks web fonts).
