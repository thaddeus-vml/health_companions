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
Common keys: `k` eyebrow (Area · topic), `h` headline (the takeaway, sentence case), `lede` optional context, `src` sources line, `bg` = main | soft | white | dark, `notes` speaker notes, `band:{h,p,s}` optional so-what strip. Header, footer, logos and page numbers are added for you.

### Choose the layout from the shape of the content (never cards by default)
| Content shape | Layout `t` | Keys |
|---|---|---|
| One idea that must land | `statement` | `h` (the statement), `sub` |
| One number | `bignum` | `v`, `l`, `b` or `p` (context), `icon` |
| 3-5 numbers | `statrow` | `stats:[{v, l, s, icon}]` |
| Figures with a trend or mix | `chart` | `chart:{type, labels, series:[{name, values}], unit}`, `take:{k, big, h, p}` |
| Status numbers | `kpi` | `kpis:[{l, v, d, up, good, vs, spark:[..], s, icon}]` (`d` the change, `vs` what it compares with) |
| Opening summary | `exec` | `msg`, `supports:[{h, p, icon}]` |
| Agenda | `agenda` | `items:[{h, p}]`, `at` (current index) |
| Two options or change | `compare` / `beforeafter` | `left:{h, b, p, icon}`, `right:{..}`, `vs`, `verdict` |
| Prioritising | `matrix` | `x:[low, high]`, `y:[low, high]`, `q:[tl, tr, bl, br]` (each `{h, b}`), `hl` |
| Strategy or framework | `pillars` | `roof`, `items:[{icon, h, p}]`, `base` |
| Hierarchy | `pyramid` | `levels:[{l, p}]` (top first) |
| Drop-off | `funnel` | `stages:[{v, l, p}]` |
| Steps | `process` | `steps:[{h, p}]` |
| Dated milestones | `timeline` | `items:[{d, h, p}]` |
| Plan over time | `roadmap` | `phases:[..]`, `lanes:[{h, items:[{h, from, to, s:'done'or'risk', m:1 for a milestone}]}]`, `now` |
| Task plan | `gantt` | `phases:[..]`, `tasks:[{h, who, from, to, s, m}]` |
| 3-6 parallel items | `icons` | `items:[{icon, h, p}]`, `cols` |
| Voices | `quote` / `voices` | `q, who` / `quotes:[{q, who}]` |
| A decision | `decision` | `q`, `options:[{h, p, pick:true}]`, `rec`, `ask` |
| Actions | `next` | `steps:[{h, p, who, when, s:'done'or'next'or'risk'}]` |
| Workstream status | `scorecard` | `rows:[{h, who, rag:'g'or'a'or'r'or'n', st, p}]` |
| Risks | `risks` | `risks:[{h, l:1-3, i:1-3, p}]` |
| Markets or teams | `markets` / `people` | `markets:[{h, s:'live'or'plan'or'risk', st, p}]` / `people:[{n, r, p}]` |
| Detail | `table` | `cols, rows, w, hl` (row to highlight) |
| Image | `image` / `split` | `img, h, caption` / `img` or `right`, `p` or `b` |
| Sources | `sources` | `items:[{t, url, d}]` |
| Text with a picture | `textimage` (picture right) / `imagetext` (picture left) | `lead`, `p`, `b`, `img` (an "Image to come" panel shows when there is none), `imgNote`, `cta` |
| Simple cards | `cards` | `cards:[{tag, h, p, b, big, s}]`, `cols` |
| Text beside cards | `textcards` | `lead`, `p`, `b`, `cards:[{h, p}]` (2-4) |
| Text in columns | `columns` | `lead`, `columns:[{h, p, b}]` (2-4) |
| Structure | `cover`, `section`, `closing` | `h, sub` |
| Anything else | `cards` or `html` | see below |

Chart types: `column`, `bar`, `stacked`, `line`, `area`, `doughnut`, `pie`. `unit`: `%`, `k`, `£`, `$`, `€` or a word. Charts export as editable PowerPoint charts.

Icons: `icon:'lucide:heart-pulse'` or `icon:'phosphor:brain'` (about 300 curated: health, people, data, process, channels). One family per deck. Icons support a point; never decorate.

Variety rules (the viewer's design check warns when broken): no more than two slides in a row with the same layout; at least four layout families in a deck of 8+; card layouts on 40% of slides or fewer; a breather (statement, big number, quote, section or image) every 4-5 slides. Text grows to fill a light slide and shrinks to fit a full one.

### Cards and free layout
`{t:'cards', cards:[card], cols}` or `body:[...]` blocks - `{cards:[card], cols}`, `{stats:[{v,l,st}], cols}`, `{table:{cols,rows,w}}`, `{band:{h,p,s}}`, `{steps:[{h,p}]}`, `{items:[{d,h,p}]}`, `{b:[..]}`, `{p:'..'}`. Card: `{h, p, b, big, tag, table, src, s:'white'|'soft'|'dark'|'accent', span}`.

`html` composes a body from parts: `<div class="grid g2|g3|g4|g5">` or `style="grid-template-columns:1.4fr 1fr"`; `<div class="row">`; cards `<div class="c">` (`c n` dark, `c t` soft, `c a` accent) with `<span class="tag">`, `<h3>`, `<div class="big">`, `<ul class="bl"><li><i></i><span>..</span></li></ul>`, `<table>`, `<div class="s">source</div>`; `<div class="band dark">`. Never `<style>`, `<script>`, web images, gradients or your own SVG.

Design principles: one message per slide, stated in the headline; every figure carries its qualifier and source; one dark element for the so what; split a slide rather than cut facts.

## Document blocks
`{h:'Heading'}`, `{h2:'Sub-heading'}`, `{p:'Paragraph'}` (or array), `{ul:[..]}`, `{ol:[..]}`, `{table:{cols,rows,w}}`, `{stats:[{v,l}]}` or `{cards:[card], cols?}`, `{note:{h, b:[..] or 'text'}}`, `{quote:'..', who}`, `{src:'..'}`, `{pb:1}` page break.

## Rules
- Write only the spec. Never write CSS or slide HTML.
- One idea per slide; headlines are the takeaway in sentence case.
- Every figure keeps its source in `src` or the card `src`.
- 6-14 slides for a deck unless asked otherwise.

## Viewer
Decks open like PowerPoint: a scrollable slide rail on the left, one slide on stage with Previous / Next (arrow keys), and Slides / Sorter / Outline views plus Present.
Documents get a page rail; web pages get a Desktop / Tablet / Mobile width switch. Every artifact has a Brand switch (themes of the same client plus neutral)
and a Download button that offers PowerPoint / Word and PDF. PowerPoint files include branded slide masters for adding new slides.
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
