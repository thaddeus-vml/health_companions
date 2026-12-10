# Health Companions studio spec (for the agent)

Make every deck, report, brief, document or web page as an **HTML artifact** containing ONLY one of these (no CSS, no other HTML):

Deck:
```html
<script src="https://cdn.jsdelivr.net/gh/<owner>/health_companions@<tag>/studio.js"></script>
<script>mmDeck({theme:'abbvie/corporate', title:'...', date:'...', slides:[ ... ]});</script>
```
Document (Word / A4 PDF):
```html
<script src="https://cdn.jsdelivr.net/gh/<owner>/health_companions@<tag>/studio.js"></script>
<script>mmDoc({theme:'abbvie/corporate', title:'...', k:'eyebrow', sub:'...', date:'...', blocks:[ ... ]});</script>
```
The artifact opens in a viewer with a **Download** button: PowerPoint + PDF for decks, Word + PDF for documents.

## Themes
Set `theme` to `client/brand`. Each agent's system prompt says which themes it may use. Themes in this repository:
- `abbvie/corporate` - AbbVie corporate (navy, light blue, DM Sans).
- `abbvie/migraine` - AbbVie Migraine (green and grey, Inter Tight / Inter, "Supported by AbbVie").
- `default` - neutral (black, white, grey, DM Sans). Use for anything without an approved client theme.
Ask once if unclear. Options: `draft:false` removes draft labels (only when the user says the content is approved); `font:'safe'` makes the PowerPoint and Word files use Arial.

## Text
Plain strings. `**bold**`, `[[tag]]` for a pill label, `\n` for a line break. `[text](url)` for a link. Keep facts and source ids exactly as in the agent's sources.

## Slides
Common keys: `k` eyebrow (Area · topic), `h` headline (the takeaway, sentence case), `lede` optional context, `src` sources line with source ids, `bg` = main | soft | white | dark, `notes` speaker notes. The header, footer, logos and page number are added for you.

You design each slide. Compose the body freely with `html` using the parts below, the way a senior designer would lay out that content: choose the structure the content needs (a row of cards, an asymmetric split, stats over a takeaway, a table beside a callout, two stacked rows), vary it across the deck, and keep it dense and readable like a consulting pack. The engine fits text, exports it to PowerPoint and PDF, and warns if a slide is overfull.

Parts (class names) for `html`:
- Layout: `<div class="grid g2|g3|g4|g5">` equal columns, or `<div class="grid" style="grid-template-columns:1.4fr 1fr">` any ratio; `s2`/`s3` span columns; `<div class="row">` equal-height flex row; `style="display:flex;flex-direction:column;gap:12px"` for a stacked column. Blocks in the body are spaced automatically.
- Cards: `<div class="c">` white, `c n` dark (key point), `c t` soft, `c a` accent. Inside: `<span class="tag">Label</span>`, `<h3>Heading</h3>`, text, `<div class="big">46%</div>`, `<ul class="bl"><li><i></i><span>Bullet</span></li></ul>`, `<table>`, `<div class="s">Source 12</div>`.
- Band: `<div class="band dark"><b>Implication.</b> text</div>` (also `band` soft, `band accent`).
- Table: `<table><tr><th>..</th></tr><tr><td>..</td></tr></table>` (optional `<colgroup><col style="width:20%">...`).
- Text helpers: `<b>`, `small`, `muted`, `lead`.
Do not write `<style>`, `<script>`, images from the web, SVG or CSS gradients (they do not export).

Quicker alternative for simple slides: `body:[...]` blocks - `{cards:[card], cols}`, `{stats:[{v,l,st}], cols}`, `{table:{cols,rows,w}}`, `{band:{h,p,s}}`, `{steps:[{h,p}]}`, `{items:[{d,h,p}]}`, `{b:[..]}`, `{p:'..'}`. Card: `{h, p, b, big, tag, table, src, s:'white'|'soft'|'dark'|'accent', span}`.

Other slide types: `{t:'cover', k, h, sub, meta?}`, `{t:'section', h:'Two-line\ntitle'}`, `{t:'quote', q, who}`, `{t:'closing', h, sub}`.

Design principles: one message per slide, stated in the headline; every card carries a specific fact, number or quote with its qualifier and source id; use one dark card or band for the "so what"; fill the slide without crowding (about 60-140 words of body); mix layouts across the deck; split a slide rather than shrink or cut facts.

Example (dummy content):
```js
{k:'Research · customer survey', h:'What 500 customers told us about onboarding (2025)', src:'Survey report, page 4',
 html:'<div class="grid g4"><div class="c"><div class="big">62%</div>finished setup on the first day</div> ... </div><div class="band t"><b>Implication.</b> Shorten the first step...</div>'}
```

## Document blocks
`{h:'Heading'}`, `{h2:'Sub-heading'}`, `{p:'Paragraph'}` (or array), `{ul:[..]}`, `{ol:[..]}`, `{table:{cols,rows,w}}`, `{stats:[{v,l}]}` or `{cards:[card], cols?}`, `{note:{h, b:[..] or 'text'}}`, `{quote:'..', who}`, `{src:'..'}`, `{pb:1}` page break.

## Rules
- Write only the spec. Never write CSS or slide HTML.
- One idea per slide; headlines are the takeaway in sentence case.
- Every figure keeps its source in `src` or the card `src`.
- 6-14 slides for a deck unless asked otherwise.

## Viewer
Every artifact opens in a viewer: one slide at a time with Previous / Next (arrow keys), counter and thumbnails, a Slide / Grid switch,
a Brand switch (themes of the same client plus neutral) and a Download button that offers PowerPoint / Word and PDF.
If the host shows artifacts in a sandboxed frame that blocks downloads, the Download button explains how to save the artifact as HTML,
open it, and download from there.

## Web pages: mmPage
```html
<script src="https://cdn.jsdelivr.net/gh/<owner>/health_companions@<tag>/studio.js"></script>
<script>mmPage({theme:'default', title:'...', k:'eyebrow', sub:'...', date:'...', sections:[{k, h, lede, nav, blocks:[...]}]});</script>
```
Blocks: `{p}`, `{b:[..]}`, `{ol:[..]}`, `{stats:[{v,l,s}]}`, `{cards:[..]}`, `{table:{cols,rows,w}}`, `{note:{h,b}}`, `{quote,who}`,
`{timeline:[{d,h,p,who,s:'done'|'next'|'risk'}]}`, `{steps:[{h,p}]}`, `{links:[{t,url,d}]}`, `{src}`.

## Links
`[text](https://...)` works in any text. Links are clickable in the downloaded PowerPoint and PDF, and on pages opened directly in a browser.
