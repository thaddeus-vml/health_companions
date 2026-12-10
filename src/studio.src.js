/*! Health Companions studio v__VERSION__ - branded decks, documents and pages for AI agent artifacts.
 * One script tag, then mmDeck({...}) or mmDoc({...}). Exports: PowerPoint (native, editable), PDF (vector, fonts embedded), Word (native).
 * Themes live in themes/<client>/<brand>/theme.js and load on demand (e.g. theme:'client/brand').
 * Spec reference: SPEC.md in the repo. Fonts: SIL OFL (fonts/OFL.txt). */
(function () {
  'use strict';
  var VERSION = '__VERSION__';
  var SRC = (document.currentScript && document.currentScript.src) || '';
  var BASE = window.MMS_BASE || SRC.replace(/[^\/]*$/, '');
  var VENDOR = Object.assign({
    pptx: 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js',
    jspdf: 'https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js',
    docx: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js'
  }, window.MMS_VENDOR || {});
  /* ------------------------------------------------------------------ themes: themes/<client>/<brand>/theme.js registers itself */
  var THEMES = {}, ALIAS = { default: 'agency/default', neutral: 'agency/default', agency: 'agency/default' };
  window.HC = window.HC || {};
  window.HC.theme = function (id, def) { def.id = id; THEMES[id] = def; };
  function themeId(cfg) { var t = String(cfg.theme || 'agency/default').toLowerCase().replace(/^\/+|\/+$/g, ''); return ALIAS[t] || t; }
  function loadTheme(cfg) {
    var id = themeId(cfg);
    if (!/^[a-z0-9_-]+\/[a-z0-9_-]+$/.test(id)) return Promise.reject(new Error('Unknown theme "' + cfg.theme + '"'));
    return loadScript(BASE + 'themes/' + id + '/theme.js', function () { return !!THEMES[id]; }).then(function () { var T = THEMES[id]; if (!T || T.id !== id) throw new Error('Theme ' + id + ' did not load cleanly'); return T; });
  }

  /* ------------------------------------------------------------------ helpers */
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function md(s) { return esc(s).replace(/\[([^\[\]]+)\]\((https?:\/\/[^\s)]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>').replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\[\[(.+?)\]\]/g, '<span class="tag">$1</span>').replace(/\n/g, '<br>'); }
  function arr(x) { return x == null ? [] : (Array.isArray(x) ? x : [x]); }
  function loadScript(url, test) {
    return new Promise(function (res, rej) {
      if (test()) return res();
      var s = document.createElement('script'); s.src = url; s.onload = function () { test() ? res() : rej(new Error('Loaded but not available: ' + url)); };
      s.onerror = function () { rej(new Error('Could not load ' + url)); }; document.head.appendChild(s);
    });
  }
  var FRAMED = (function () { try { return window.self !== window.top; } catch (e) { return true; } })();
  var fontCache = {};
  function fontB64(file, T) {
    if (T && T.fontData && T.fontData[file]) return Promise.resolve(T.fontData[file]);
    if (fontCache[file]) return fontCache[file];
    fontCache[file] = fetch(BASE + 'fonts/' + file).then(function (r) { if (!r.ok) throw new Error('font ' + file); return r.arrayBuffer(); }).then(function (b) {
      var u = new Uint8Array(b), s = '', i, n = 0x8000; for (i = 0; i < u.length; i += n) s += String.fromCharCode.apply(null, u.subarray(i, i + n)); return btoa(s);
    });
    return fontCache[file];
  }
  function fname(cfg, ext) { return (cfg.file || cfg.title || 'Document').replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '_') + '.' + ext; }
  function save(blob, name) { var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000); }
  function rgb(c) {
    var m = /rgba?\(([^)]+)\)/.exec(c || ''); if (!m) return null;
    var p = m[1].split(/[ ,\/]+/).filter(Boolean).map(parseFloat), a = p.length > 3 ? p[3] : 1; if (!(a > 0)) return null;
    return { r: p[0], g: p[1], b: p[2], a: a, hex: [p[0], p[1], p[2]].map(function (v) { return ('0' + Math.round(v).toString(16)).slice(-2); }).join('').toUpperCase() };
  }
  function blendHex(fg, bg, a) {
    function h(x) { return [0, 2, 4].map(function (i) { return parseInt(x.substr(i, 2), 16); }); }
    var f = h(fg), b = h(bg); return f.map(function (v, i) { return ('0' + Math.round(v * a + b[i] * (1 - a)).toString(16)).slice(-2); }).join('').toUpperCase();
  }

  /* ------------------------------------------------------------------ CSS */
  function lum(h) { h = String(h || '#000000').replace('#', ''); var c = [0, 2, 4].map(function (i) { var x = parseInt(h.substr(i, 2), 16) / 255; return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); }); return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]; }
  function contrast(a, b) { var x = lum(a), y = lum(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); }
  /* accent that stays visible on the slide background, and the ink that reads on it */
  function accOf(T) { var v = T.v, a = hexOk(v.accent) && contrast(v.accent, v.main) >= 1.45 ? v.accent : v.dark; return { acc: a, ink: contrast(a, v.dark) >= 4 ? v.dark : '#FFFFFF', mark: hexOk(v.accent) && contrast(v.accent, v.main) >= 3 ? v.accent : v.head, tone: hexOk(v.cardSoft2) && contrast(v.cardSoft2, v.main) >= 1.12 ? v.cardSoft2 : '#' + blendHex(String(v.dark).replace('#', ''), String(v.main).replace('#', ''), 0.16) }; }
  function css(T) {
    var v = T.v, A = accOf(T), vars = Object.keys(v).map(function (k) { return '--' + k + ':' + v[k]; }).join(';') + ';--acc:' + A.acc + ';--accInk:' + A.ink + ';--tone:' + A.tone + ';--mark:' + A.mark + ';--r:' + (T.radius != null ? T.radius : 4) + 'px;--hw:' + (T.headW || 700) + ';--fhd:' + (T.headW === 400 ? "'MMS Body',Arial,Helvetica,sans-serif" : "'MMS Head','MMS Body',Arial,Helvetica,sans-serif");
    /* Fonts are registered from bytes in fontsReady(): no @font-face URLs, so font-src CSP cannot block them. */
    return (T.fontData ? '' :
      "@font-face{font-family:'MMS Body';src:url(" + BASE + "fonts/" + T.files.r + ") format('truetype');font-weight:400}" +
      "@font-face{font-family:'MMS Body';src:url(" + BASE + "fonts/" + T.files.b + ") format('truetype');font-weight:700}" +
      "@font-face{font-family:'MMS Head';src:url(" + BASE + "fonts/" + T.files.h + ") format('truetype');font-weight:700}") +
      ":root{" + vars + ";--fb:'MMS Body',Arial,Helvetica,sans-serif;--fh:'MMS Head','MMS Body',Arial,Helvetica,sans-serif}" +
      "html,body{margin:0;background:#d4d9dd}" +
      ".mmbar{position:sticky;top:0;z-index:20;display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:8px 14px;background:var(--dark);color:var(--onDark);font:13px Arial,Helvetica,sans-serif}" +
      ".mmbar .tt{font-weight:700;flex:1;min-width:140px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}" +
      ".mmbar button{font:700 12px Arial,Helvetica,sans-serif;border:0;border-radius:6px;padding:8px 12px;cursor:pointer;background:var(--accent);color:var(--dark)}" +
      ".mmbar button.s{background:transparent;color:var(--onDark);border:1px solid var(--accent)}.mmbar button:disabled{opacity:.6;cursor:wait}" +
      ".mmbar .st{font-size:11px;opacity:.85}" +
      ".mmwarn{background:#fff3cd;color:#5c4400;padding:8px 14px;font:12px Arial,sans-serif}" +
      ".mmhint{padding:8px 14px;background:#fff8e1;color:#3d2e00;border-bottom:1px solid #f0d98a;font:13px/1.45 Arial,Helvetica,sans-serif}.mmhint.ok{background:#e8f5e9;color:#103d14;border-color:#a5d6a7}.mmhint b{font-weight:700}.mmsteps{margin:8px 0 2px;padding:12px 16px;background:#fff;border:2px solid #c9a227;border-radius:8px;color:#071D49}.mmsteps ol{margin:6px 0 0;padding-left:20px}.mmsteps li{margin:4px 0}.mmsteps.flash{animation:mmflash 1.2s ease 2}@keyframes mmflash{50%{box-shadow:0 0 0 4px rgba(201,162,39,.45)}}.mmkey{display:inline-block;border:1px solid #8a7a3a;border-radius:4px;padding:0 5px;background:#fffdf3;font-weight:700}" +
      "" +
      "" +
      ".slot>.pg{position:absolute;left:0;top:0;transform-origin:0 0}" +
      /* slide */
      ".pg{box-sizing:border-box;width:1280px;height:720px;overflow:hidden;background:var(--main);color:var(--ink);font-family:var(--fb);padding:44px 56px 0;display:flex;flex-direction:column}" +
      ".pg *{box-sizing:border-box}" +
      ".pg.soft{background:var(--soft)}.pg.white{background:var(--white)}.pg.dark{background:var(--dark);color:var(--onDark)}" +
      ".pg h1,.pg h2,.pg h3,.pg .big,.pg .numt{font-family:var(--fh);font-weight:700;margin:0;color:var(--head)}" +
      ".pg.dark h1,.pg.dark h2{color:var(--headDark)}.pg.dark .c h3{color:var(--head)}" +
      ".pg h2{font-family:var(--fhd);font-weight:var(--hw);font-size:calc(48px*var(--kh,1));line-height:1.06;letter-spacing:-.025em;margin:0 0 10px;max-width:1100px}" +
      ".pg .k{font-size:12px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;margin:0 0 8px;opacity:.85}" +
      ".pg.dark .k{color:var(--kDark);opacity:1}" +
      ".pg .lede{font-size:calc(19px*var(--kf,1));line-height:1.4;margin:4px 0 6px;max-width:980px;opacity:.85}" +
      ".pg .main{flex:1;min-height:0;display:flex;flex-direction:column;font-size:calc(15.5px*var(--kf,1));line-height:1.42;padding-bottom:6px;padding-top:14px}" +
      ".pg .bot{height:78px;flex:0 0 auto;position:relative}" +
      ".pg .src{position:absolute;left:0;right:0;top:4px;font-size:11px;line-height:1.3;opacity:.8}" +
      ".pg .ft{position:absolute;left:0;right:0;bottom:22px;display:flex;align-items:center;gap:14px}" +
      ".pg .ft img{display:block;width:auto}.pg .ft .ln{flex:1;height:1px;background:currentColor;opacity:.9}.pg .ft .n{font-size:11px}" +
      ".pg .draft{position:absolute;right:56px;top:20px;font-size:10.5px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;opacity:.7}" +
      ".pg .grid{display:grid;gap:12px;align-items:stretch;min-height:0}" +
      ".pg .c{background:var(--card);color:var(--ink);border-radius:var(--r);padding:20px 22px;min-width:0;overflow:hidden}" +
      ".pg .c.dark{background:var(--cardDark);color:var(--cardDarkInk)}.pg .c.dark h3,.pg .c.dark .big{color:var(--white)}" +
      ".pg .c.soft{background:var(--cardSoft)}.pg.soft .c.soft{background:var(--cardSoft2)}.pg .c.accent{background:var(--accent)}" +
      ".pg .c.none{background:transparent;padding:0}" +
      ".pg .main>.fillx{flex:1 1 auto}.pg.measure .main>.fillx{flex:0 0 auto}.pg .main>*+*{margin-top:12px}.pg .band{border-radius:var(--r);padding:14px 20px;background:var(--cardSoft);color:var(--ink)}.pg .band.dark{background:var(--cardDark);color:var(--cardDarkInk)}.pg .band.dark b{color:var(--white)}.pg .band.accent{background:var(--accent)}.pg .band.white{background:var(--card)}" +
      ".pg .bp{margin:0}.pg .bp+.bp{margin-top:6px}" +
      ".pg .g2{grid-template-columns:repeat(2,minmax(0,1fr))}.pg .g3{grid-template-columns:repeat(3,minmax(0,1fr))}.pg .g4{grid-template-columns:repeat(4,minmax(0,1fr))}.pg .g5{grid-template-columns:repeat(5,minmax(0,1fr))}" +
      ".pg .s2{grid-column:span 2}.pg .s3{grid-column:span 3}.pg .row{display:flex;gap:12px;align-items:stretch}.pg .row>*{flex:1;min-width:0}.pg .grow{flex:1}" +
      ".pg .c.n{background:var(--cardDark);color:var(--cardDarkInk)}.pg .c.n h3,.pg .c.n .big{color:var(--white)}.pg .c.t{background:var(--cardSoft)}.pg.soft .c.t{background:var(--cardSoft2)}.pg .c.a{background:var(--accent)}" +
      ".pg .small{font-size:.86em}.pg .muted{opacity:.75}.pg .lead{font-size:1.15em;line-height:1.35}" +
      ".pg .c h3{font-size:1.2em;line-height:1.2;margin:0 0 7px}" +
      ".pg .c p,.pg .tx p{margin:0 0 6px}.pg .c p:last-child{margin-bottom:0}" +
      ".pg .big{font-size:2.75em;line-height:1.02;margin:0 0 6px}" +
      ".pg .c .s,.pg .cap{font-size:.76em;opacity:.75;margin-top:6px}" +
      ".pg .c img.im{display:block;width:100%;height:150px;object-fit:cover;border-radius:8px;margin:0 0 10px}" +
      ".pg ul.bl{list-style:none;margin:0 0 6px;padding:0}.pg ul.bl li{position:relative;padding-left:1.05em;margin:0 0 .28em}" +
      ".pg ul.bl li>i{position:absolute;left:.15em;top:.62em;width:.34em;height:.34em;border-radius:50%;background:currentColor}" +
      ".pg ul.bl li>span{display:block}" +
      ".pg .tx{font-size:1.24em}.pg .tx ul.bl li{margin-bottom:.5em}" +
      ".pg table{width:100%;border-collapse:collapse;background:var(--white);font-size:.93em;line-height:1.36;color:var(--ink)}" +
      ".pg th{background:var(--dark);color:var(--white);text-align:left;padding:7px 10px;font-weight:700;vertical-align:top}" +
      ".pg td{padding:6px 10px;border-bottom:1px solid var(--rule);vertical-align:top}.pg tr:last-child td{border-bottom:0}" +
      ".pg .c table{margin-top:8px}" +
      ".pg .tag{display:inline-block;font-size:.72em;font-weight:700;letter-spacing:.06em;text-transform:uppercase;padding:2px 8px;border-radius:20px;background:var(--tagBg);color:var(--tagInk);margin:0 4px 6px 0;line-height:1.5;vertical-align:1px}" +
      ".pg .tag.l{background:var(--accent);color:var(--dark)}" +
      ".pg .sec{display:flex;align-items:center;gap:40px;height:100%}" +
      ".pg .num{flex:0 0 auto;width:300px;height:300px;border-radius:50%;background:var(--numBg);margin-left:-120px;display:flex;align-items:center;justify-content:center}" +
      ".pg .numt{color:var(--numInk);font-size:150px;line-height:1}" +
      ".pg .sec h1{font-size:64px;line-height:1.05}.pg .sec .sub{font-size:20px;margin-top:14px;max-width:760px}" +
      ".pg .flow{display:flex;gap:8px;align-items:stretch}" +
      ".pg .st2{flex:1;background:var(--card);border-radius:12px;padding:12px 14px;min-width:0}.pg .st2.dark{background:var(--cardDark);color:var(--cardDarkInk)}.pg .st2.dark h3{color:var(--white)}" +
      ".pg .st2 h3{font-size:1.1em;margin:0 0 4px}.pg .arw{flex:0 0 auto;display:flex;align-items:center}.pg .arw div{font-size:22px;font-weight:700}" +
      ".pg .tl{display:grid;gap:12px;position:relative;padding-top:26px}.pg .tl .bar{position:absolute;left:0;right:0;top:9px;height:3px;background:var(--dark);opacity:.85}" +
      ".pg .tl .it{position:relative;min-width:0}.pg .tl .dot{position:absolute;left:0;top:-23px;width:14px;height:14px;border-radius:50%;background:var(--dark)}" +
      ".pg .tl .d{font-weight:700;font-size:.85em;letter-spacing:.06em;text-transform:uppercase;margin:0 0 4px}.pg .tl h3{font-size:1.15em;margin:0 0 4px}" +
      ".pg .q{max-width:1000px;margin:auto 0}.pg .qt{font-family:var(--fh);font-weight:700;font-size:calc(40px*var(--kf,1));line-height:1.2;color:var(--head)}.pg.dark .qt{color:var(--headDark)}.pg .who{font-size:18px;margin-top:22px}" +
      ".pg.cov{padding:0;position:relative;display:block}" +
      ".pg.cov .bgi{position:absolute;left:0;top:0;width:1280px;height:720px;object-fit:cover}" +
      ".pg.cov .panel{position:absolute;left:40px;top:40px;right:150px;bottom:40px;border-radius:28px;background:var(--panel)}" +
      ".pg.cov .in{position:absolute;left:104px;top:104px;right:214px}" +
      ".pg.cov .k{color:var(--kDark);opacity:1}.pg.cov h1{font-size:58px;line-height:1.02;color:var(--headDark);max-width:820px}" +
      ".pg.cov .sub{font-size:20px;line-height:1.4;color:var(--onDark);margin-top:22px;max-width:760px}" +
      ".pg.cov .meta{font-size:15px;color:var(--kDark);margin-top:34px;max-width:760px}.pg.cov .meta.abs{position:absolute;left:72px;bottom:64px;right:420px;margin:0;font-size:13px}" +
      ".pg.cov .cstrip{position:absolute;left:104px;right:214px;bottom:76px;display:flex;align-items:center;gap:16px;color:var(--onDark)}.pg.cov .cstrip img{display:block;width:auto}.pg.cov .cstrip .ln{flex:1;height:1px;background:currentColor}" +
      ".pg.cov .lg{position:absolute;right:64px;bottom:52px;display:flex;gap:18px;align-items:flex-end}.pg.cov .lg img{display:block;width:auto}" +
      ".pg.cov.nop .in{left:72px;top:150px;right:360px}.pg.cov.nop .lg{top:56px;bottom:auto;right:64px;flex-direction:column;align-items:flex-end;gap:26px}" +
      ".pg.cov.nop h1{font-size:64px;max-width:none}.pg.cov.cl .in{top:230px}" +
      ".pg .split{display:grid;grid-template-columns:1.15fr .85fr;gap:40px;min-height:0;flex:1}" +
      ".pg .split .ph{width:100%;height:100%;object-fit:cover;border-radius:var(--r);display:block}" + designCss();
  }

  /* ------------------------------------------------------------------ slide renderers */
  var DRAFT = 'Draft - not reviewed - not approved';
  function bgClass(s, def) { var b = s.bg || def || 'main'; b = { blue: 'main', tint: 'soft', light: 'soft', navy: 'dark', green: 'dark' }[b] || b; return b === 'main' ? '' : ' ' + b; }
  function cardClass(st) { st = { navy: 'dark', green: 'dark', tint: 'soft', blue: 'accent', light: 'soft' }[st] || st; return st && st !== 'white' ? ' ' + st : ''; }
  function bullets(b) { b = arr(b); return b.length ? '<ul class="bl">' + b.map(function (x) { return '<li><i></i><span>' + md(x) + '</span></li>'; }).join('') + '</ul>' : ''; }
  function table(t) {
    var w = arr(t.w), tot = w.reduce(function (a, b) { return a + b; }, 0);
    return '<table>' + (w.length ? '<colgroup>' + w.map(function (x) { return '<col style="width:' + (100 * x / tot).toFixed(2) + '%">'; }).join('') + '</colgroup>' : '') +
      (t.cols ? '<tr>' + arr(t.cols).map(function (h) { return '<th>' + md(h) + '</th>'; }).join('') + '</tr>' : '') +
      arr(t.rows).map(function (r, ri) { return '<tr' + (t.hl === ri ? ' class="hrow"' : '') + '>' + arr(r).map(function (d) { return '<td>' + md(d) + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>';
  }
  function card(d) {
    if (typeof d === 'string') d = { p: d };
    return '<div class="c' + cardClass(d.s) + '"' + (d.span ? ' style="grid-column:span ' + d.span + '"' : '') + '>' + (d.img ? '<img class="im" src="' + esc(d.img) + '" crossorigin="anonymous">' : '') +
      (d.tag ? '<span class="tag' + (d.s === 'dark' || d.s === 'navy' ? ' l' : '') + '">' + md(d.tag) + '</span>' : '') +
      (d.big ? '<div class="big">' + md(d.big) + '</div>' : '') + (d.h ? '<h3>' + md(d.h) + '</h3>' : '') +
      arr(d.p).map(function (p) { return '<p>' + md(p) + '</p>'; }).join('') + bullets(d.b) + (d.table ? table(d.table) : '') +
      (d.src ? '<div class="s">' + md(d.src) + '</div>' : '') + '</div>';
  }
  function cols(c, n) {
    if (Array.isArray(c)) return c.map(function (x) { return x + 'fr'; }).join(' ');
    return 'repeat(' + (c || n) + ',minmax(0,1fr))';
  }
  function head(s, cfg) {
    return (cfg.draftLabel ? '<div class="draft">' + DRAFT + '</div>' : '') + (s.k ? '<div class="k">' + md(s.k) + '</div>' : '') +
      (s.h ? '<h2>' + md(s.h) + '</h2>' : '') + (s.lede ? '<div class="lede">' + md(s.lede) + '</div>' : '');
  }
  function foot(s, n, T, dark) {
    var L = dark ? [T.img.footLDark, T.img.footRDark] : [T.img.footL, T.img.footR];
    return '<div class="bot">' + (s.src ? '<div class="src">Source: ' + md(s.src) + '</div>' : '') + '<div class="ft">' + (L[0] ? '<img src="' + L[0] + '" style="height:' + T.footH[0] + 'px">' : '') + '<div class="ln"></div><span class="n">' + n + '</span><div class="ln"></div>' + (L[1] ? '<img src="' + L[1] + '" style="height:' + T.footH[1] + 'px">' : '') + '</div></div>';
  }
  function page(s, n, cfg, T, def, inner) {
    var bc = bgClass(s, def); return '<section class="pg' + bc + '">' + head(s, cfg) + '<div class="main">' + inner + '</div>' + foot(s, n, T, bc === ' dark') + '</section>';
  }
  /* a slide body is a stack of blocks: grid rows, stats, tables, bands, text */
  function blocks(list) {
    return arr(list).map(function (b) {
      if (typeof b === 'string') return '<p class="bp">' + md(b) + '</p>';
      if (b.cards || b.stats) {
        var cs = arr(b.cards || b.stats); if (b.stats) cs = cs.map(function (x) { return typeof x === 'string' ? x : { big: x.v || x.big, p: x.l || x.p, src: x.s || x.src, s: x.st || x.style, h: x.h, span: x.span }; });
        var nc = Array.isArray(b.cols) ? b.cols.length : (b.cols || Math.min(Math.max(cs.length, 1), 5));
        return '<div class="grid" style="grid-template-columns:' + cols(b.cols, nc) + '">' + cs.map(card).join('') + '</div>';
      }
      if (b.table) return table(b.table);
      if (b.band) { var d = typeof b.band === 'string' ? { p: b.band } : b.band; var st = cardClass(d.s || 'dark'); return '<div class="band' + st + '">' + (d.h ? '<b>' + md(d.h) + '</b> ' : '') + md(d.p || '') + '</div>'; }
      if (b.steps) return R._flow(b.steps);
      if (b.items) return R._tl(b.items);
      if (b.b) return bullets(b.b);
      if (b.p) return arr(b.p).map(function (x) { return '<p class="bp">' + md(x) + '</p>'; }).join('');
      return '';
    }).join('');
  }
  var R = {
    page: function (s, n, cfg, T) { return page(s, n, cfg, T, 'main', blocks(s.body)); },
    html: function (s, n, cfg, T) { return page(s, n, cfg, T, 'main', String(s.html).replace(/<\/?(script|iframe|object|embed|link|meta|style)[^>]*>/gi, '')); },
    cover: function (s, n, cfg, T, closing) {
      var C = T.cover, nop = !C.panel, L = [T.img.coverL, T.img.coverR];
      var bg = s.img ? '<img class="bgi" src="' + esc(s.img) + '" crossorigin="anonymous">' : (T.img.coverBg ? '<img class="bgi" src="' + T.img.coverBg + '">' : '');
      var meta = closing ? '' : '<div class="meta">' + md(s.meta || [cfg.date, cfg.draft !== false ? 'Draft from source-bound records. Not reviewed. Not approved.' : ''].filter(Boolean).join(' · ')) + '</div>';
      var inner = (s.k && !closing ? '<div class="k">' + md(s.k) + '</div>' : '') + '<h1>' + md(s.h || (closing ? 'Thank you' : cfg.title)) + '</h1>' + (s.sub ? '<div class="sub">' + md(s.sub) + '</div>' : '');
      if (!nop) return '<section class="pg cov dark' + (closing ? ' cl' : '') + '" style="background:var(--dark)">' + bg + '<div class="panel"></div><div class="in">' + inner + meta + '</div>' +
        '<div class="cstrip">' + (L[0] ? '<img src="' + L[0] + '" style="height:' + C.logoH[0] + 'px">' : '') + '<div class="ln"></div>' + (L[1] ? '<img src="' + L[1] + '" style="height:' + C.logoH[1] + 'px">' : '') + '</div></section>';
      var lg = '<div class="lg">' + L.filter(Boolean).map(function (u, i) { return '<img src="' + u + '" style="height:' + C.logoH[i] + 'px">'; }).join('') + '</div>';
      return '<section class="pg cov dark nop' + (closing ? ' cl' : '') + '" style="background:var(--dark)">' + bg + '<div class="in">' + inner + '</div>' + meta.replace('class="meta"', 'class="meta abs"') + lg + '</section>';
    },
    closing: function (s, n, cfg, T) { return R.cover(s, n, cfg, T, true); },
    section: function (s, n, cfg, T) {
      var bc = bgClass(s, 'main');
      return '<section class="pg' + bc + '">' + (cfg.draftLabel ? '<div class="draft">' + DRAFT + '</div>' : '') + '<div class="main"><div class="sec"><div class="num"><div class="numt">' + esc(s.n) + '</div></div><div><h1>' + md(s.h) + '</h1>' + (s.sub ? '<div class="sub">' + md(s.sub) + '</div>' : '') + '</div></div></div>' + foot(s, n, T, bc === ' dark') + '</section>';
    },
    grid: function (s, n, cfg, T) {
      var cs = arr(s.cards || s.stats || s.items);
      if (s.stats) cs = cs.map(function (x) { return typeof x === 'string' ? x : { big: x.v || x.big, p: x.l || x.p, src: x.s || x.src, s: x.st || x.style, h: x.h }; });
      var nc = Array.isArray(s.cols) ? s.cols.length : (s.cols || Math.min(Math.max(cs.length, 1), 4));
      return page(s, n, cfg, T, 'main', '<div class="grid" style="grid-template-columns:' + cols(s.cols, nc) + '">' + cs.map(card).join('') + '</div>' + (s.band ? blocks([{ band: s.band }]) : ''));
    },
    table: function (s, n, cfg, T) { return page(s, n, cfg, T, 'main', table(s) + (s.band ? blocks([{ band: s.band }]) : '')); },
    text: function (s, n, cfg, T) { return page(s, n, cfg, T, 'main', '<div class="tx">' + arr(s.p).map(function (p) { return '<p>' + md(p) + '</p>'; }).join('') + bullets(s.b) + '</div>'); },
    _flow: function (st) {
      st = arr(st); return '<div class="flow">' + st.map(function (d, i) {
        return (i ? '<div class="arw"><div>&rarr;</div></div>' : '') + '<div class="st2' + (i === st.length - 1 ? ' dark' : '') + '"><div class="nm">' + ('0' + (i + 1)).slice(-2) + '</div>' + (d.h ? '<h3>' + md(d.h) + '</h3>' : '') + arr(d.p || d.b).map(function (p) { return '<p>' + md(p) + '</p>'; }).join('') + '</div>';
      }).join('') + '</div>';
    },
    _tl: function (it) {
      it = arr(it); return '<div class="tl" style="grid-template-columns:repeat(' + Math.max(it.length, 1) + ',minmax(0,1fr))"><div class="bar"></div>' + it.map(function (d) {
        return '<div class="it"><div class="dot"></div>' + (d.d ? '<div class="d">' + md(d.d) + '</div>' : '') + (d.h ? '<h3>' + md(d.h) + '</h3>' : '') + arr(d.p).map(function (p) { return '<p>' + md(p) + '</p>'; }).join('') + bullets(d.b) + '</div>';
      }).join('') + '</div>';
    },
    process: function (s, n, cfg, T) { return page(s, n, cfg, T, 'main', R._flow(s.steps) + (s.band ? blocks([{ band: s.band }]) : '')); },
    timeline: function (s, n, cfg, T) { return page(s, n, cfg, T, 'main', R._tl(s.items) + (s.band ? blocks([{ band: s.band }]) : '')); },
    split: function (s, n, cfg, T) {
      var vis = s.img ? '<img class="ph" src="' + esc(s.img) + '" crossorigin="anonymous">' : s.right ? card(s.right) :
        '<div class="phx">' + ic('lucide:image') + '<span>' + md(s.imgNote || 'Image to come') + '</span></div>';
      var txt2 = s.left ? card(Object.assign({ s: 'none' }, s.left)) : '<div class="tx">' + (s.lead ? '<p class="ld">' + md(s.lead) + '</p>' : '') + arr(s.p).map(function (p) { return '<p>' + md(p) + '</p>'; }).join('') + bullets(s.b) + (s.cta ? '<p class="cta">' + md(s.cta) + '</p>' : '') + '</div>';
      var flip = s.side === 'left', c = cols(s.cols || (flip ? [0.9, 1.1] : [1.1, 0.9]));
      return L(s, n, cfg, T, 'split', '<div class="split fillx" style="grid-template-columns:' + c + '">' + (flip ? '<div class="vis">' + vis + '</div><div class="txc">' + txt2 + '</div>' : '<div class="txc">' + txt2 + '</div><div class="vis">' + vis + '</div>') + '</div>');
    },
    textcards: function (s, n, cfg, T) {
      var cs = arr(s.cards);
      return L(s, n, cfg, T, 'textcards', '<div class="tcs fillx"><div class="txc"><div class="tx">' + (s.lead ? '<p class="ld">' + md(s.lead) + '</p>' : '') + arr(s.p).map(function (p) { return '<p>' + md(p) + '</p>'; }).join('') + bullets(s.b) + '</div></div><div class="tcc">' + cs.map(card).join('') + '</div></div>');
    },
    columns: function (s, n, cfg, T) {
      var cl = arr(s.cols2 || s.columns);
      return L(s, n, cfg, T, 'columns', (s.lead ? '<p class="ld">' + md(s.lead) + '</p>' : '') + '<div class="tcol" style="grid-template-columns:repeat(' + Math.max(cl.length, 1) + ',minmax(0,1fr))">' + cl.map(function (d) { d = typeof d === 'string' ? { p: d } : d; return '<div>' + (d.h ? '<h3>' + md(d.h) + '</h3>' : '') + P(d.p) + bullets(d.b) + '</div>'; }).join('') + '</div>');
    },
    quote: function (s, n, cfg, T) {
      var bc = bgClass(s, 'main');
      return '<section class="pg' + bc + '">' + (cfg.draftLabel ? '<div class="draft">' + DRAFT + '</div>' : '') + '<div class="main"><div class="q"><div class="qt">' + md(s.q) + '</div>' + (s.who ? '<div class="who">' + md(s.who) + '</div>' : '') + '</div></div>' + foot(s, n, T, bc === ' dark') + '</section>';
    }
  };
  R.textimage = R.split; R.imagetext = function (s, n, cfg, T) { return R.split(Object.assign({}, s, { side: 'left' }), n, cfg, T); }; R.cards = R.grid; R.stats = R.grid; R.title = R.cover; R.bullets = R.text; R.agenda = R.text;
  R.two = function (s, n, cfg, T) { s.cards = [s.left, s.right].filter(Boolean); s.cols = s.cols || 2; return R.grid(s, n, cfg, T); };

  /* ------------------------------------------------------------------ designer: layout library, charts, icons
     Every layout is drawn from boxes, circles, lines, text and tables, so it exports natively to PowerPoint and as vector PDF.
     SVG is used only for icons and curved chart plots (rasterised at 4x on export); charts also export as native,
     editable PowerPoint charts. Families feed the layout critic. */
  var FAMILY = {
    cover: 'open', title: 'open', closing: 'open', section: 'open', agenda: 'open',
    statement: 'message', quote: 'message', voices: 'message', exec: 'message', text: 'message', bullets: 'message',
    bignum: 'numbers', statrow: 'numbers', chart: 'numbers', kpi: 'numbers',
    process: 'sequence', timeline: 'sequence', roadmap: 'sequence', gantt: 'sequence', funnel: 'sequence',
    compare: 'compare', beforeafter: 'compare', matrix: 'compare', table: 'compare', scorecard: 'compare',
    pillars: 'structure', pyramid: 'structure', icons: 'structure', markets: 'structure', people: 'structure',
    grid: 'cards', cards: 'cards', stats: 'cards', two: 'cards', page: 'cards', html: 'custom',
    split: 'media', image: 'media', textimage: 'media', imagetext: 'media', textcards: 'cards', columns: 'message', decision: 'governance', next: 'governance', risks: 'governance', sources: 'governance'
  };
  var BREATHER = { statement: 1, quote: 1, bignum: 1, section: 1, image: 1, voices: 1, cover: 1, title: 1, closing: 1 };
  var ICONS = null;
  window.HC.icons = function (set) { ICONS = Object.assign(ICONS || {}, set); };
  function needIcons(x) { var j = JSON.stringify(x); return /"(icon)"\s*:|(lucide|phosphor):[a-z0-9-]+/.test(j) || (/"t":"(split|textimage|imagetext)"/.test(j) && !/"img"/.test(j)); }
  function iconsReady(cfg) { return needIcons(cfg.slides || cfg.sections || cfg) && !ICONS ? loadScript(BASE + 'icons/icons.js', function () { return !!ICONS; }).catch(function (e) { if (window.console) console.warn('HC icons unavailable:', e && e.message); }) : Promise.resolve(); }
  function ic(name, cls) {
    if (!name || !ICONS) return '';
    var id = /:/.test(name) ? name : 'lucide:' + name, d = ICONS[id] || ICONS['phosphor:' + name]; if (!d) return '';
    var ph = /^phosphor:/.test(id) || (!ICONS[id] && ICONS['phosphor:' + name]);
    return '<svg class="ico' + (cls ? ' ' + cls : '') + '" xmlns="http://www.w3.org/2000/svg" viewBox="' + (ph ? '0 0 256 256" fill="currentColor"' : '0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"') + ' aria-hidden="true">' + d + '</svg>';
  }
  function P(x) { return arr(x).map(function (p) { return '<p>' + md(p) + '</p>'; }).join(''); }
  function txt(d) { d = typeof d === 'string' ? { p: d } : (d || {}); return (d.tag ? '<span class="tag">' + md(d.tag) + '</span>' : '') + (d.h ? '<h3>' + md(d.h) + '</h3>' : '') + P(d.p) + bullets(d.b); }
  function band(s) { return s.band ? blocks([{ band: s.band }]) : ''; }
  function hexOk(h) { return /^#?[0-9a-f]{6}$/i.test(h || '') ? '#' + String(h).replace('#', '').toUpperCase() : null; }
  function palette(T) {
    var v = T.v, out = [];
    (T.chart || [v.dark, v.accent, v.muted, v.head, v.cardSoft2, v.rule, v.ink]).forEach(function (c) { c = hexOk(c); if (c && out.indexOf(c) < 0 && contrast(c, v.main) >= 1.45) out.push(c); });
    if (!out.length) out.push(hexOk(v.dark) || '#333333');
    return out;
  }
  function fmtv(v, u) { if (v == null || v === '') return ''; var s = typeof v === 'number' ? (Math.abs(v) >= 1000 ? v.toLocaleString('en-GB') : String(Math.round(v * 10) / 10)) : String(v); if (!u) return s; return /^[$£€]/.test(u) ? u + s : u === '%' ? s + '%' : s + ' ' + u; }

  /* ---- charts */
  function chart(c, T) {
    c = c || {}; var type = c.type || 'column', ser = arr(c.series).map(function (s) { return Array.isArray(s) ? { values: s } : s; }), lab = arr(c.labels), pal = palette(T), u = c.unit || '';
    if (!ser.length && c.values) ser = [{ name: c.name || '', values: c.values }];
    var col = function (i) { return (ser[i] && hexOk(ser[i].color)) || pal[i % pal.length]; };
    var spec = { type: type, labels: lab, series: ser.map(function (s) { return { name: s.name || '', values: arr(s.values).map(Number) }; }), unit: u };
    var leg = (ser.length > 1 && type !== 'doughnut' && type !== 'pie') ? '<div class="cleg">' + ser.map(function (s, i) { return '<span><i style="background:' + col(i) + '"></i>' + md(s.name || 'Series ' + (i + 1)) + '</span>'; }).join('') + '</div>' : '';
    var open = '<div class="ch fillx ch-' + type + '" data-chart="' + esc(JSON.stringify(spec)) + '">';
    if (type === 'bar') {
      var mxb = c.max || Math.max.apply(null, [0].concat.apply([], spec.series.map(function (s) { return s.values; }))) || 1;
      return open + leg + '<div class="hbs">' + lab.map(function (l, i) {
        return '<div class="hr"><div class="hbl">' + md(l) + '</div><div class="ht">' + spec.series.map(function (s, j) { var v = s.values[i], bc = spec.series.length === 1 && c.hl !== false ? (i === (c.hl || 0) ? col(0) : accOf(T).tone) : col(j); return '<div class="hbw"><div class="hbb" style="width:' + Math.max(0.5, 100 * (v || 0) / mxb * 0.84).toFixed(2) + '%;background:' + bc + '"></div><span class="hv">' + fmtv(v, u) + '</span></div>'; }).join('') + '</div></div>';
      }).join('') + '</div></div>';
    }
    if (type === 'doughnut' || type === 'pie') {
      var vals = spec.series[0] ? spec.series[0].values : [], tot = vals.reduce(function (a, b) { return a + (b || 0); }, 0) || 1, R0 = type === 'pie' ? 25 : 38, W = type === 'pie' ? 50 : 16, C = 2 * Math.PI * R0, off = 0;
      var segs = vals.map(function (v, i) { var len = C * (v || 0) / tot, sgm = '<circle cx="50" cy="50" r="' + R0 + '" fill="none" stroke="' + col(i).replace(/^#/, '#') + '" stroke-width="' + W + '" stroke-dasharray="' + len.toFixed(3) + ' ' + (C - len).toFixed(3) + '" stroke-dashoffset="' + (-off).toFixed(3) + '" transform="rotate(-90 50 50)"/>'; off += len; return sgm; }).join('');
      var cols2 = function (i) { return (ser[i] && hexOk(ser[i].color)) || pal[i % pal.length]; };
      return open + '<div class="pie"><div class="pw"><svg class="cs" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">' + segs + '</svg>' + (type === 'doughnut' && (c.centre || (c.centre !== false && u !== '%')) ? '<div class="pc"><b>' + md(c.centre || fmtv(tot, u)) + '</b>' + (c.centreLabel ? '<span>' + md(c.centreLabel) + '</span>' : '') + '</div>' : '') + '</div>' +
        '<div class="pl">' + lab.map(function (l, i) { return '<div class="pli"><i style="background:' + cols2(i) + '"></i><div><b>' + fmtv(vals[i], u) + '</b>' + (u === '%' ? '' : ' <span class="pp">' + Math.round(100 * (vals[i] || 0) / tot) + '%</span>') + '<div>' + md(l) + '</div></div></div>'; }).join('') + '</div></div></div>';
    }
    var stacked = type === 'stacked', n = lab.length;
    var mx = c.max || (stacked ? Math.max.apply(null, lab.map(function (l, i) { return spec.series.reduce(function (a, s) { return a + (s.values[i] || 0); }, 0); })) : Math.max.apply(null, [0].concat.apply([], spec.series.map(function (s) { return s.values; })))) || 1;
    mx = mx / 0.85;
    var plot;
    if (type === 'line' || type === 'area') {
      var X = function (i) { return n < 2 ? 50 : 4 + 92 * i / (n - 1); };
      plot = '<svg class="cs" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1000 1000" preserveAspectRatio="none">' + spec.series.map(function (s, j) {
        var pts = s.values.map(function (v, i) { return (X(i) * 10).toFixed(1) + ',' + (1000 - 1000 * (v || 0) / mx).toFixed(1); }).join(' ');
        return (type === 'area' ? '<polygon points="' + (X(0) * 10).toFixed(1) + ',1000 ' + pts + ' ' + (X(n - 1) * 10).toFixed(1) + ',1000" fill="' + col(j) + '" fill-opacity="' + (spec.series.length > 1 ? 0.18 : 0.28) + '"/>' : '') + '<polyline points="' + pts + '" fill="none" stroke="' + col(j) + '" stroke-width="3.5" stroke-linejoin="round" stroke-linecap="round" vector-effect="non-scaling-stroke"/>';
      }).join('') + '</svg>' + spec.series.map(function (s, j) {
        return s.values.map(function (v, i) { var lbl = spec.series.length === 1 && (n <= 8 || i === n - 1) || i === n - 1; return '<i class="cd" style="left:' + X(i) + '%;bottom:' + (100 * (v || 0) / mx).toFixed(2) + '%;background:' + col(j) + '"></i>' + (lbl ? '<span class="cdv" style="left:' + X(i) + '%;bottom:calc(' + (100 * (v || 0) / mx).toFixed(2) + '% + 10px)">' + fmtv(v, u) + '</span>' : ''); }).join('');
      }).join('');
      return open + leg + '<div class="chp ln">' + plot + '</div><div class="cx ln">' + lab.map(function (l, i) { return '<span style="left:' + X(i) + '%">' + md(l) + '</span>'; }).join('') + '</div></div>';
    }
    plot = lab.map(function (l, i) {
      if (stacked) { var b = 0, tot2 = 0; return '<div class="cg"><div class="cw">' + spec.series.map(function (s, j) { var v = s.values[i] || 0, h = 100 * v / mx, seg = '<div class="cb" style="bottom:' + b.toFixed(2) + '%;height:' + h.toFixed(2) + '%;background:' + col(j) + '"></div>'; b += h; tot2 += v; return seg; }).join('') + '<div class="cv" style="bottom:calc(' + b.toFixed(2) + '% + 4px)">' + fmtv(tot2, u) + '</div></div></div>'; }
      return '<div class="cg">' + spec.series.map(function (s, j) { var v = s.values[i], h = 100 * (v || 0) / mx; return '<div class="cw"><div class="cb" style="bottom:0;height:' + h.toFixed(2) + '%;background:' + col(j) + '"></div><div class="cv" style="bottom:calc(' + h.toFixed(2) + '% + 4px)">' + fmtv(v, u) + '</div></div>'; }).join('') + '</div>';
    }).join('');
    return open + leg + '<div class="chp">' + plot + '</div><div class="cx">' + lab.map(function (l) { return '<div>' + md(l) + '</div>'; }).join('') + '</div></div>';
  }

  /* ---- layouts */
  function L(s, n, cfg, T, cls, inner, def) {
    var bc = bgClass(s, def || 'main');
    return '<section class="pg ly ly-' + cls + bc + '">' + head(s, cfg) + '<div class="main">' + inner + '</div>' + foot(s, n, T, bc === ' dark') + '</section>';
  }
  Object.assign(R, {
    statement: function (s, n, cfg, T) {
      var bc = bgClass(s, 'dark');
      return '<section class="pg ly ly-statement' + bc + '">' + (cfg.draftLabel ? '<div class="draft">' + DRAFT + '</div>' : '') + '<div class="main"><div class="stm">' + (s.k ? '<div class="k">' + md(s.k) + '</div>' : '') + '<div class="rule"></div><h1>' + md(s.h) + '</h1>' + (s.sub ? '<div class="sub">' + md(s.sub) + '</div>' : '') + '</div></div>' + foot(s, n, T, bc === ' dark') + '</section>';
    },
    bignum: function (s, n, cfg, T) {
      return L(s, n, cfg, T, 'bignum', '<div class="bn fillx"><div class="bnl">' + (s.icon ? ic(s.icon, 'bi') : '') + '<div class="bnv">' + md(s.v) + '</div><div class="bnt">' + md(s.l || '') + '</div></div>' +
        ((s.b || s.p) ? '<div class="bnr">' + P(s.p) + bullets(s.b) + '</div>' : '') + '</div>' + band(s));
    },
    statrow: function (s, n, cfg, T) {
      var st = arr(s.stats), anyIc = st.some(function (x) { return x.icon; });
      return L(s, n, cfg, T, 'statrow', '<div class="sr fillx">' + st.map(function (x) { return '<div class="sri">' + (anyIc ? '<div class="si">' + ic(x.icon) + '</div>' : '') + '<div class="srv">' + md(x.v) + '</div><div class="srl">' + md(x.l || '') + '</div>' + (x.s ? '<div class="srs">' + md(x.s) + '</div>' : '') + '</div>'; }).join('') + '</div>' + band(s));
    },
    chart: function (s, n, cfg, T) {
      var tk = s.take ? '<div class="take' + (s.take.s === 'dark' || (s.take.big && s.take.s !== 'light') ? ' dark' : '') + '">' + (s.take.k ? '<div class="tk">' + md(s.take.k) + '</div>' : '') + (s.take.big ? '<div class="big">' + md(s.take.big) + '</div>' : '') + txt(s.take) + '</div>' : '';
      return L(s, n, cfg, T, 'chart', '<div class="chs fillx' + (tk ? (s.take.big ? '' : ' lite') : ' one') + '">' + chart(s.chart, T) + tk + '</div>' + band(s));
    },
    kpi: function (s, n, cfg, T) {
      var k = arr(s.kpis), nc = s.cols || Math.min(4, k.length || 1), anyIc = k.some(function (x) { return x.icon; }), anySp = k.some(function (x) { return arr(x.spark).length; });
      return L(s, n, cfg, T, 'kpi', '<div class="grid kp fillx" style="grid-template-columns:repeat(' + nc + ',minmax(0,1fr))">' + k.map(function (x) {
        var good = x.good != null ? x.good : x.up, d = String(x.d == null ? '' : x.d), sign = x.up === true && !/^[+-]/.test(d) ? '+' : x.up === false && !/^[+-]/.test(d) ? '-' : '';
        var dc = d ? '<div class="kd ' + (good === false ? 'bad' : 'good') + '">' + esc(sign) + md(d) + (x.vs ? '<span> ' + md(x.vs) + '</span>' : '') + '</div>' : '<div class="kd"></div>';
        var sp = arr(x.spark), mx = Math.max.apply(null, [1].concat(sp));
        return '<div class="kt"><div class="ktop">' + (anyIc ? '<div class="ki">' + ic(x.icon) + '</div>' : '') + '<div class="kl">' + md(x.l || '') + '</div><div class="kv">' + md(x.v) + '</div>' + dc + '</div>' +
          (anySp ? '<div class="spk">' + sp.map(function (v, i) { return '<i' + (i === sp.length - 1 ? ' class="last"' : '') + ' style="height:' + Math.max(6, 100 * v / mx).toFixed(1) + '%"></i>'; }).join('') + '</div>' : '') +
          (x.s ? '<div class="s">' + md(x.s) + '</div>' : '') + '</div>';
      }).join('') + '</div>' + band(s));
    },
    compare: function (s, n, cfg, T) {
      var a = s.left || {}, b = s.right || {}, ba = s.t === 'beforeafter';
      var col = function (d, cls, lab) { return '<div class="cpc ' + cls + '"><div class="cph">' + (d.icon ? ic(d.icon, 'ci') : '') + '<span>' + md(d.h || lab) + '</span></div><div class="cpb">' + (d.tag ? '<span class="tag">' + md(d.tag) + '</span>' : '') + P(d.p) + bullets(d.b) + '</div></div>'; };
      return L(s, n, cfg, T, 'compare', '<div class="cp fillx">' + col(a, 'a', ba ? 'Before' : '') + '<div class="vs"><i></i><span>' + (ba ? '&rarr;' : md(s.vs || 'vs')) + '</span></div>' + col(b, 'b', ba ? 'After' : '') + '</div>' + (s.verdict ? blocks([{ band: { h: 'So what', p: s.verdict, s: 'accent' } }]) : band(s)));
    },
    matrix: function (s, n, cfg, T) {
      var q = arr(s.q), x = arr(s.x), y = arr(s.y), hl = s.hl;
      return L(s, n, cfg, T, 'matrix', '<div class="mx fillx"><div class="mya"><span>' + md(y[1] || 'High') + '</span><span>' + md(y[0] || 'Low') + '</span></div><div class="mxg">' +
        [0, 1, 2, 3].map(function (i) { return '<div class="mq' + (i === hl ? ' pick' : '') + '">' + txt(q[i] || {}) + '</div>'; }).join('') + '</div><div></div><div class="mxa"><span>' + md(x[0] || 'Low') + '</span>' + (s.xl ? '<b>' + md(s.xl) + '</b>' : '') + '<span>' + md(x[1] || 'High') + '</span></div></div>' + (s.yl ? '<div class="myl">' + md('Vertical: ' + s.yl) + '</div>' : ''));
    },
    pillars: function (s, n, cfg, T) {
      var it = arr(s.items);
      return L(s, n, cfg, T, 'pillars', (s.roof ? '<div class="roof">' + md(s.roof) + '</div>' : '') + '<div class="pls fillx" style="grid-template-columns:repeat(' + Math.max(it.length, 1) + ',minmax(0,1fr))">' + it.map(function (d, i) { return '<div class="pll"><div class="nm">' + ('0' + (i + 1)).slice(-2) + '</div>' + (d.icon ? ic(d.icon, 'pi') : '') + txt(d) + '</div>'; }).join('') + '</div>' + (s.base ? '<div class="base">' + md(s.base) + '</div>' : ''));
    },
    pyramid: function (s, n, cfg, T) {
      var lv = arr(s.levels), m = lv.length;
      return L(s, n, cfg, T, 'pyramid', '<div class="pyr fillx">' + lv.map(function (d, i) { var w = m < 2 ? 70 : 34 + 66 * i / (m - 1); return '<div class="pyl"><div class="pyb"><div class="pys' + (i === 0 ? ' top' : '') + '" style="width:' + w.toFixed(1) + '%"><span>' + md(d.l || d.h) + '</span></div></div><div class="pyt">' + (d.l ? '<h3>' + md(d.h) + '</h3>' : '') + P(d.p) + bullets(d.b) + '</div></div>'; }).join('') + '</div>');
    },
    funnel: function (s, n, cfg, T) {
      var st = arr(s.stages), m = st.length;
      return L(s, n, cfg, T, 'funnel', '<div class="pyr fun fillx">' + st.map(function (d, i) { var w = m < 2 ? 80 : 100 - 58 * i / (m - 1); return '<div class="pyl"><div class="pyb"><div class="pys' + (i === m - 1 ? ' top' : '') + '" style="width:' + w.toFixed(1) + '%"><span>' + (d.v != null ? '<b>' + md(d.v) + '</b> ' : '') + md(d.l || d.h) + '</span></div></div><div class="pyt">' + (d.l ? '<h3>' + md(d.h) + '</h3>' : '') + P(d.p) + '</div></div>'; }).join('') + '</div>' + band(s));
    },
    roadmap: function (s, n, cfg, T) {
      var ph = arr(s.phases), np = Math.max(ph.length, 1), lanes = arr(s.lanes), pal = palette(T);
      var nowx = s.now != null ? '<div class="now" style="left:' + (100 * s.now / np).toFixed(2) + '%"><span>' + md(s.nowLabel || 'Today') + '</span></div>' : '';
      return L(s, n, cfg, T, 'roadmap', '<div class="rm fillx' + (s.t === 'gantt' ? ' gt' : '') + '"><div class="rmh"><div></div><div class="rmp">' + ph.map(function (p) { return '<div>' + md(p) + '</div>'; }).join('') + '</div></div>' +
        lanes.map(function (ln, li) {
          return '<div class="rml"><div class="rmn">' + md(ln.h || '') + (ln.who ? '<span>' + md(ln.who) + '</span>' : '') + '</div><div class="rmt">' + ph.map(function () { return '<i></i>'; }).join('') + arr(ln.items).map(function (it) {
            var f = +it.from || 0, t = it.to != null ? +it.to : f + 1, st = it.s === 'done' ? ' done' : it.s === 'risk' ? ' risk' : it.m ? ' ms' : '';
            if (it.m) return '<div class="rmm' + (f / np > 0.75 ? ' rt' : '') + '" style="left:' + (100 * f / np).toFixed(2) + '%"><b></b><span>' + md(it.h || '') + '</span></div>';
            return '<div class="rmb' + st + '" style="left:' + (100 * f / np).toFixed(2) + '%;width:calc(' + (100 * (t - f) / np).toFixed(2) + '% - 4px)' + (it.s && hexOk(it.s) ? ';background:' + hexOk(it.s) : (!st && s.colour !== false ? ';background:' + pal[li % Math.min(pal.length, 3)] : '')) + '"><span>' + md(it.h || '') + '</span></div>';
          }).join('') + '</div></div>';
        }).join('') + nowx + '</div>' + band(s));
    },
    gantt: function (s, n, cfg, T) { var t = Object.assign({}, s, { lanes: arr(s.tasks).map(function (k) { return { h: k.h, who: k.who, items: [{ h: k.l || '', from: k.from, to: k.to, s: k.s, m: k.m }] }; }), colour: false }); return R.roadmap(t, n, cfg, T); },
    icons: function (s, n, cfg, T) {
      var it = arr(s.items), nc = s.cols || (it.length === 4 ? 4 : Math.min(3, it.length || 1));
      return L(s, n, cfg, T, 'icons', '<div class="grid icg fillx" style="grid-template-columns:repeat(' + nc + ',minmax(0,1fr))">' + it.map(function (d) { return '<div class="icc">' + (d.icon ? '<div class="icb">' + ic(d.icon) + '</div>' : '') + '<div>' + txt(d) + '</div></div>'; }).join('') + '</div>' + band(s));
    },
    agenda: function (s, n, cfg, T) {
      var it = arr(s.items || s.b), two = it.length > 5;
      return L(s, n, cfg, T, 'agenda', '<div class="ag fillx' + (two ? ' two' : '') + '">' + it.map(function (d, i) { d = typeof d === 'string' ? { h: d } : d; return '<div class="agi' + (s.at === i ? ' on' : '') + '"><div class="agn">' + ('0' + (i + 1)).slice(-2) + '</div><div class="agt"><h3>' + md(d.h || '') + '</h3>' + P(d.p) + '</div></div>'; }).join('') + '</div>');
    },
    exec: function (s, n, cfg, T) {
      var sp = arr(s.supports);
      return L(s, n, cfg, T, 'exec', '<div class="ex fillx"><div class="exm">' + (s.mk ? '<div class="k">' + md(s.mk) + '</div>' : '') + '<div class="exq">' + md(s.msg || '') + '</div></div><div class="exs">' + sp.map(function (d, i) { return '<div class="exi"><div class="exn">' + ('0' + (i + 1)).slice(-2) + '</div><div>' + txt(d) + '</div></div>'; }).join('') + '</div></div>');
    },
    decision: function (s, n, cfg, T) {
      var op = arr(s.options);
      return L(s, n, cfg, T, 'decision', (s.q ? '<div class="dq"><span>Decision</span>' + md(s.q) + '</div>' : '') + '<div class="grid dop fillx" style="grid-template-columns:repeat(' + Math.max(op.length, 1) + ',minmax(0,1fr))">' + op.map(function (d, i) { return '<div class="c' + (d.pick ? ' dark pick' : '') + '"><div class="dol">Option ' + String.fromCharCode(65 + i) + (d.pick ? ' · Recommended' : '') + '</div>' + txt(d) + '</div>'; }).join('') + '</div>' +
        (s.rec || s.ask ? '<div class="dra">' + (s.rec ? '<div><b>Recommendation</b>' + md(s.rec) + '</div>' : '') + (s.ask ? '<div><b>What we need</b>' + md(s.ask) + '</div>' : '') + '</div>' : ''));
    },
    next: function (s, n, cfg, T) {
      var st = arr(s.steps);
      return L(s, n, cfg, T, 'next', '<div class="nx fillx">' + st.map(function (d, i) { d = typeof d === 'string' ? { h: d } : d; return '<div class="nxi ' + esc(d.s || '') + '"><div class="nxn">' + ('0' + (i + 1)).slice(-2) + '</div><div class="nxt"><b>' + md(d.h || '') + '</b>' + (d.p ? '<span>' + md(d.p) + '</span>' : '') + '</div>' + (d.who ? '<div class="chip">' + md(d.who) + '</div>' : '<div></div>') + (d.when ? '<div class="chip d">' + md(d.when) + '</div>' : '<div></div>') + '</div>'; }).join('') + '</div>' + band(s));
    },
    scorecard: function (s, n, cfg, T) {
      var rows = arr(s.rows), RAG = { g: 'On track', a: 'At risk', r: 'Off track', n: 'Not started' };
      return L(s, n, cfg, T, 'scorecard', '<div class="sc fillx"><div class="sch"><div>' + md(s.c1 || 'Area') + '</div><div>' + md(s.c2 || 'Status') + '</div><div>' + md(s.c3 || 'Comment') + '</div></div>' + rows.map(function (r) { var k = (r.rag || 'n').charAt(0).toLowerCase(); return '<div class="scr"><div><b>' + md(r.h || '') + '</b>' + (r.who ? '<span>' + md(r.who) + '</span>' : '') + '</div><div class="rag"><i class="r' + k + '"></i>' + md(r.st || RAG[k] || '') + '</div><div>' + md(r.p || '') + '</div></div>'; }).join('') + '</div>' + band(s));
    },
    risks: function (s, n, cfg, T) {
      var rk = arr(s.risks), cells = [];
      for (var li = 3; li >= 1; li--) for (var im = 1; im <= 3; im++) { var sc = li * im, here = []; rk.forEach(function (r, j) { if ((+r.l || 2) === li && (+r.i || 2) === im) here.push(j + 1); }); cells.push('<div class="hm lv' + (sc >= 6 ? 3 : sc >= 3 ? 2 : 1) + '">' + here.map(function (k) { return '<b>' + k + '</b>'; }).join('') + '</div>'); }
      return L(s, n, cfg, T, 'risks', '<div class="rk fillx"><div class="hmw"><div class="hmy">Likelihood</div><div class="hmg">' + cells.join('') + '</div><div class="hmx">Impact</div></div><div class="rkl">' + rk.map(function (r, j) { return '<div class="rki"><b class="rkn">' + (j + 1) + '</b><div><b>' + md(r.h || '') + '</b>' + (r.p ? '<span>' + md(r.p) + '</span>' : '') + '</div></div>'; }).join('') + '</div></div>');
    },
    voices: function (s, n, cfg, T) {
      var q = arr(s.quotes);
      return L(s, n, cfg, T, 'voices', '<div class="grid vo fillx" style="grid-template-columns:repeat(' + Math.max(q.length, 1) + ',minmax(0,1fr))">' + q.map(function (d) { return '<div class="voi"><div class="vom">&ldquo;</div><div class="voq">' + md(d.q || '') + '</div>' + (d.who ? '<div class="vow">' + md(d.who) + '</div>' : '') + '</div>'; }).join('') + '</div>', 'soft');
    },
    image: function (s, n, cfg, T) {
      var bc = bgClass(s, 'dark');
      return '<section class="pg ly ly-image' + bc + '">' + (s.img ? '<img class="fbi" src="' + esc(s.img) + '" crossorigin="anonymous">' : '') + '<div class="imc">' + (s.k ? '<div class="k">' + md(s.k) + '</div>' : '') + '<h2>' + md(s.h || '') + '</h2>' + (s.caption ? '<p>' + md(s.caption) + '</p>' : '') + '</div>' + (s.src ? '<div class="ims">' + md(s.src) + '</div>' : '') + '</section>';
    },
    markets: function (s, n, cfg, T) {
      var m = arr(s.markets), nc = s.cols || Math.min(m.length > 4 ? 3 : m.length || 1, 4);
      return L(s, n, cfg, T, 'markets', '<div class="grid mk fillx" style="grid-template-columns:repeat(' + nc + ',minmax(0,1fr))">' + m.map(function (d) { return '<div class="mkt ' + esc(d.s || '') + '"><div class="mkh"><h3>' + md(d.h || '') + '</h3>' + (d.st || d.s ? '<span class="mkst"><i></i>' + md(d.st || d.s) + '</span>' : '') + '</div>' + P(d.p) + bullets(d.b) + '</div>'; }).join('') + '</div>' + band(s));
    },
    people: function (s, n, cfg, T) {
      var pp = arr(s.people), nc = s.cols || Math.min(4, pp.length || 1);
      return L(s, n, cfg, T, 'people', '<div class="grid pe fillx" style="grid-template-columns:repeat(' + nc + ',minmax(0,1fr))">' + pp.map(function (d) { var ini = String(d.n || '?').split(/\s+/).map(function (w) { return w.charAt(0); }).join('').slice(0, 2).toUpperCase(); return '<div class="pei"><div class="pea"><span>' + esc(d.i || ini) + '</span></div><div><h3>' + md(d.n || '') + '</h3>' + (d.r ? '<div class="per">' + md(d.r) + '</div>' : '') + P(d.p) + '</div></div>'; }).join('') + '</div>' + band(s));
    },
    sources: function (s, n, cfg, T) {
      var it = arr(s.items);
      return L(s, n, cfg, T, 'sources', '<ol class="so' + (it.length > 7 ? ' two' : '') + '">' + it.map(function (d) { d = typeof d === 'string' ? { t: d } : d; return '<li>' + (d.url ? '<a href="' + esc(d.url) + '" target="_blank" rel="noopener">' + md(d.t || d.url) + '</a>' : md(d.t || '')) + (d.d ? '<span>' + md(d.d) + '</span>' : '') + '</li>'; }).join('') + '</ol>', 'soft');
    }
  });
  R.beforeafter = R.compare; R.vs = R.compare; R.stat = R.bignum; R.dashboard = R.kpi; R.icongrid = R.icons; R.summary = R.exec; R.nextsteps = R.next; R.heatmap = R.risks; R.quotes = R.voices; R.owners = R.people; R.appendix = R.sources;

  function designCss() {
    /* Editorial system: big type, hairline rules and whitespace instead of boxes, square panels (--r), one dark panel for emphasis.
       No coloured accent bars, no icon bubbles, no card soup. */
    var H = "font-family:var(--fhd);font-weight:var(--hw);letter-spacing:-.015em;";
    return ".pg .ico{width:1em;height:1em;display:block;flex:0 0 auto}" +
      ".pg .nm{" + H + "font-size:calc(44px*min(var(--kf,1),1.1));line-height:1;color:var(--mark);letter-spacing:-.02em}" +
      /* statement */
      ".ly-statement .main{justify-content:center}.ly-statement .stm{max-width:1060px}" +
      ".ly-statement h1{" + H + "font-size:calc(64px*min(var(--kf,1),1.1));line-height:1.04;letter-spacing:-.025em}.pg.dark.ly-statement h1{color:var(--headDark)}" +
      ".ly-statement .k{margin-bottom:22px}.ly-statement .sub{font-size:24px;line-height:1.4;margin-top:28px;max-width:860px;opacity:.85}" +
      /* big number */
      ".bn{display:grid;grid-template-columns:minmax(0,1.1fr) minmax(0,1fr);gap:64px;align-items:center}" +
      ".bnv{font-family:var(--fh);font-weight:700;font-size:calc(200px*min(var(--kf,1),1.05));line-height:.86;color:var(--head);letter-spacing:-.045em;white-space:nowrap}.pg.dark .bnv{color:var(--headDark)}" +
      ".bnt{font-size:calc(26px*min(var(--kf,1),1.15));line-height:1.3;margin-top:22px;max-width:540px}.bnr{min-width:0;font-size:1.1em;background:var(--card);border-radius:var(--r);padding:34px 36px}.bnr p{margin:0 0 12px}.bnl .bi{font-size:40px;color:var(--mark);margin-bottom:20px}" +
      /* stat row */
      ".sr{display:flex;align-items:stretch;gap:14px}.sri{flex:1;min-width:0;background:var(--card);border-radius:var(--r);padding:28px 28px 30px;display:flex;flex-direction:column;justify-content:flex-end}" +
      ".srv{font-family:var(--fh);font-weight:700;font-size:calc(84px*min(var(--kf,1),1.1));line-height:.95;color:var(--head);letter-spacing:-.035em;white-space:nowrap}.pg.dark .srv{color:var(--headDark)}" +
      ".srl{font-size:1.1em;line-height:1.35;margin-top:16px}.srs{font-size:.74em;opacity:.7;margin-top:12px}.sri .si{height:46px;margin-bottom:auto;color:var(--mark)}.sri .si .ico{font-size:30px}" +
      /* charts */
      ".chs{display:grid;grid-template-columns:minmax(0,2fr) minmax(0,1fr);gap:14px;min-height:0}.chs.lite{grid-template-columns:minmax(0,2.5fr) minmax(0,1fr)}.chs.one{grid-template-columns:minmax(0,1fr)}.chs>.ch{background:var(--card);border-radius:var(--r);padding:26px 30px 20px}" +
      ".take{background:var(--card);border-radius:var(--r);color:var(--ink);padding:30px 32px;display:flex;flex-direction:column}.take h3,.take .big{color:var(--head)}.take.dark{background:var(--cardDark);color:var(--cardDarkInk)}.take.dark h3,.take.dark .big{color:var(--white)}" +
      ".take .big{font-size:calc(64px*min(var(--kf,1),1.1));letter-spacing:-.03em;margin:0 0 14px}.take h3{font-family:var(--fhd);font-weight:var(--hw);font-size:1.75em;line-height:1.15;letter-spacing:-.01em;margin:0 0 12px}.take p{margin:0 0 8px}.take .tk{font-size:11px;font-weight:700;letter-spacing:.14em;text-transform:uppercase;opacity:.7;margin:0 0 18px}" +
      ".ch{display:flex;flex-direction:column;min-height:0;min-width:0}.cleg{display:flex;gap:22px;flex-wrap:wrap;font-size:.84em;margin:0 0 12px}.cleg span{display:flex;align-items:center;gap:8px}.cleg i{width:10px;height:10px;display:block}" +
      ".chp{flex:1;min-height:120px;position:relative;display:flex;gap:5%;padding:30px 1% 0;border-bottom:1px solid currentColor}.cg{flex:1;display:flex;gap:4px;min-width:0}.cw{flex:1;position:relative;min-width:0}" +
      ".cb{position:absolute;left:0;right:0}.cv{position:absolute;left:-20px;right:-20px;text-align:center;font-weight:700;font-size:1.05em;line-height:1.1}" +
      ".cx{display:flex;gap:5%;padding:10px 1% 0;font-size:.84em;line-height:1.25;opacity:.85}.cx>div{flex:1;text-align:center;min-width:0}" +
      ".chp.ln{display:block;padding:0;margin-top:30px}.chp.ln .cs{position:absolute;left:0;top:0;width:100%;height:100%;overflow:visible}" +
      ".cd{position:absolute;width:10px;height:10px;border-radius:50%;transform:translate(-50%,50%);border:0}.cdv{position:absolute;transform:translateX(-50%);font-weight:700;white-space:nowrap;font-size:.95em}" +
      ".cx.ln{display:block;position:relative;height:2.4em;padding:0}.cx.ln span{position:absolute;top:10px;transform:translateX(-50%);white-space:nowrap}" +
      ".hbs{flex:1;display:flex;flex-direction:column;justify-content:space-around;gap:12px}.hr{display:grid;grid-template-columns:minmax(0,.75fr) minmax(0,2.25fr);gap:24px;align-items:center;padding:4px 0}.hbl{text-align:left;line-height:1.25;font-weight:700}" +
      ".ht{display:flex;flex-direction:column;gap:4px}.hbw{display:flex;align-items:center;gap:12px}.hbb{height:38px;flex:0 0 auto;border-radius:2px}.hv{font-family:var(--fh);font-weight:700;white-space:nowrap;font-size:1.3em;color:var(--head)}" +
      ".pie{flex:1;display:flex;align-items:center;gap:48px;min-height:0}.pw{position:relative;height:100%;max-height:420px;aspect-ratio:1;flex:0 0 auto}.pw .cs{position:absolute;left:0;top:0;width:100%;height:100%}" +
      ".pc{position:absolute;left:20%;right:20%;top:30%;bottom:30%;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center}.pc b{font-family:var(--fh);font-size:2.4em;line-height:1;color:var(--head)}.pc span{font-size:.85em;margin-top:6px}" +
      ".pl{flex:1;display:flex;flex-direction:column;min-width:0}.pli{display:flex;gap:14px;align-items:baseline;padding:12px 0;border-top:1px solid var(--rule)}.pli:last-child{border-bottom:1px solid var(--rule)}.pli>i{width:12px;height:12px;flex:0 0 auto;display:block}.pli b{font-family:var(--fh);font-size:1.6em;letter-spacing:-.02em;min-width:2.6em;display:inline-block}.pp{opacity:.7;font-size:.9em}.pli>div{display:flex;gap:14px;align-items:baseline}" +
      /* kpi: columns divided by hairlines, no tiles */
      ".kp{min-height:0;gap:14px!important}.kt{background:var(--card);border-radius:var(--r);padding:28px 28px 26px;display:flex;flex-direction:column;justify-content:space-between;min-width:0}" +
      ".ktop{display:flex;flex-direction:column}.ki{height:38px;color:var(--mark)}.ki .ico{font-size:26px}.kl{font-size:.74em;font-weight:700;letter-spacing:.12em;text-transform:uppercase;opacity:.7;min-height:2.6em}" +
      ".kv{font-family:var(--fh);font-weight:700;font-size:calc(58px*min(var(--kf,1),1.15));line-height:1;color:var(--head);margin:6px 0 12px;letter-spacing:-.03em;white-space:nowrap}" +
      ".kd{font-weight:700;font-size:.95em;min-height:1.4em}.kd span{font-weight:400;opacity:.75;color:var(--ink)}.kd.good{color:#1a7f37}.kd.bad{color:#b42318}" +
      ".spk{height:96px;display:flex;align-items:flex-end;gap:6px;margin-top:22px;padding-top:12px;border-top:1px solid var(--rule)}.spk i{flex:1;background:var(--tone);display:block}.spk i.last{background:var(--head)}.kt .s{font-size:.72em;opacity:.7;margin-top:10px}" +
      /* compare: plain left, dark right, hairline between */
      ".cp{display:grid;grid-template-columns:minmax(0,1fr) 60px minmax(0,1fr);min-height:0}.cpc{display:flex;flex-direction:column;min-width:0}" +
      ".cph{display:flex;align-items:center;gap:12px;" + H + "font-size:1.7em;line-height:1.1;padding:0 0 18px;margin:0 0 18px;border-bottom:1px solid var(--rule);color:var(--head)}" +
      ".cpc.b{background:var(--cardDark);color:var(--cardDarkInk);border-radius:var(--r);padding:30px 32px}.cpc.b .cph{color:var(--white);border-color:rgba(255,255,255,.25)}.cpc.a{background:var(--card);border-radius:var(--r);padding:30px 32px}" +
      ".cpb{flex:1;font-size:1.08em}.cph .ci{font-size:26px}.vs{display:flex;align-items:center;justify-content:center;position:relative}.vs>i{display:none}" +
      ".vs span{width:44px;height:44px;border-radius:50%;background:var(--head);color:var(--card);display:flex;align-items:center;justify-content:center;font-weight:700;font-size:12px;letter-spacing:.08em;text-transform:uppercase}" +
      /* matrix: hairline cross, one quadrant in the dark panel */
      ".mx{display:grid;grid-template-columns:110px minmax(0,1fr);grid-template-rows:minmax(0,1fr) auto;gap:10px 18px;min-height:0}" +
      ".mya{display:flex;flex-direction:column;justify-content:space-between;text-align:right;font-weight:700;font-size:.82em;letter-spacing:.06em;text-transform:uppercase;opacity:.8;padding:16px 0}" +
      ".mxg{display:grid;grid-template-columns:1fr 1fr;grid-template-rows:1fr 1fr;gap:12px;min-height:0}" +
      ".mq{background:var(--card);border-radius:var(--r);padding:24px 28px;min-width:0;overflow:hidden}" +
      ".mq h3{font-size:1.25em;margin:0 0 8px}.mq.pick{background:var(--cardDark);color:var(--cardDarkInk);border-color:transparent}.mq.pick h3{color:var(--white)}" +
      ".mxa{display:flex;justify-content:space-between;font-weight:700;font-size:.82em;letter-spacing:.06em;text-transform:uppercase;opacity:.8}.mxa b{font-weight:700}.myl{font-size:.8em;opacity:.7;margin-top:6px}" +
      /* pillars: statement roof, numbered columns between hairlines */
      ".roof{" + H + "font-size:1.9em;line-height:1.15;color:var(--head);max-width:1000px}" +
      ".pls{display:grid;gap:14px;min-height:0;margin-top:26px!important}.pll{background:var(--card);border-radius:var(--r);padding:30px 30px;min-width:0;display:flex;flex-direction:column}" +
      ".pll .nm{margin-bottom:22px}.pll .pi{font-size:30px;color:var(--mark);margin-bottom:16px}.pll h3{font-size:1.3em;margin:0 0 10px}" +
      ".base{font-size:.8em;font-weight:700;letter-spacing:.1em;text-transform:uppercase;opacity:.75;padding-top:16px;border-top:1px solid var(--rule)}" +
      /* pyramid and funnel */
      ".pyr{display:flex;flex-direction:column;gap:6px;min-height:0}.pyl{flex:1;display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:40px;align-items:stretch;min-height:0}" +
      ".pyb{display:flex;justify-content:center}.pys{background:var(--tone);color:var(--head);display:flex;align-items:center;justify-content:center;text-align:center;padding:6px 16px;font-weight:700;font-size:1.1em;border-radius:var(--r)}.pys.top{background:var(--cardDark);color:var(--white)}" +
      ".pyl:nth-child(even) .pys:not(.top){background:var(--card);color:var(--head)}.pyt{display:flex;flex-direction:column;justify-content:center;border-bottom:1px solid var(--rule)}.pyt p{margin:0}.pyt h3{font-size:1.15em;margin:0 0 4px}.pys b{font-family:var(--fh);font-size:1.25em;margin-right:6px}" +
      /* roadmap and gantt */
      ".rm{position:relative;display:flex;flex-direction:column;min-height:0}.rmh,.rml{display:grid;grid-template-columns:210px minmax(0,1fr);gap:14px}.rmp{display:flex}.rmp>div{flex:1;font-weight:700;font-size:.8em;letter-spacing:.1em;text-transform:uppercase;padding:0 0 10px 10px;border-left:1px solid var(--rule);opacity:.85}" +
      ".rml{flex:1;min-height:0;border-top:1px solid var(--rule)}.rmn{font-weight:700;padding:8px 0;display:flex;flex-direction:column;justify-content:center;line-height:1.25}.rmn span{font-weight:400;font-size:.82em;opacity:.75}" +
      ".rmt{position:relative;display:flex}.rmt>i{flex:1;border-left:1px solid var(--rule);display:block}.rmb{position:absolute;top:26%;bottom:26%;margin-left:3px;border-radius:2px;background:var(--dark);color:var(--white);display:flex;align-items:center;padding:0 12px;overflow:hidden;font-size:.88em;font-weight:700;line-height:1.15}" +
      ".rmb.done{background:var(--tone)!important;color:var(--ink)}.rmb.risk{background:#b42318!important;color:#fff}.gt .rmb{background:var(--dark)}" +
      ".rmm{position:absolute;top:50%;display:flex;align-items:center;gap:8px;transform:translate(-8px,-50%);white-space:nowrap;font-weight:700;font-size:.88em}.rmm.rt{flex-direction:row-reverse;transform:translate(calc(-100% + 8px),-50%)}.rmm b{width:16px;height:16px;border-radius:50%;background:var(--card);border:3px solid var(--dark);display:block;flex:0 0 auto}" +
      ".now{position:absolute;top:0;bottom:0;margin-left:224px;width:0;border-left:2px dashed #b42318}.now span{position:absolute;top:-4px;left:6px;font-size:.76em;font-weight:700;color:#b42318;white-space:nowrap}" +
      /* icon grid: line icons, no bubbles */
      ".icg{gap:14px}.icc{display:flex;flex-direction:column;gap:16px;min-width:0;background:var(--card);border-radius:var(--r);padding:28px 30px}.icb{color:var(--mark);font-size:40px}.icc h3{font-size:1.25em;margin:0 0 6px}.icc p{margin:0;opacity:.9}" +
      /* agenda */
      ".ag{display:flex;flex-direction:column;justify-content:center}.ag:not(.two) .agi{flex:1 1 0;max-height:120px;align-items:center}.ag.two{display:grid;grid-template-columns:1fr 1fr;grid-auto-rows:1fr;column-gap:56px;align-content:center}" +
      ".agi{display:flex;gap:28px;align-items:baseline;padding:16px 0;border-top:1px solid var(--rule)}.agi:last-child{border-bottom:1px solid var(--rule)}.agn{" + H + "font-size:calc(30px*var(--kf,1));line-height:1;color:var(--mark);flex:0 0 64px;opacity:.4}.agi.on .agn{color:var(--head);opacity:1}" +
      ".agt h3{" + H + "font-size:1.6em;margin:0}.agi.on .agt h3{color:var(--head)}.agt p{margin:6px 0 0;opacity:.75}" +
      /* executive summary */
      ".ex{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.1fr);gap:14px;min-height:0}.exm{background:var(--cardDark);color:var(--cardDarkInk);border-radius:var(--r);padding:40px 40px;display:flex;flex-direction:column;justify-content:flex-end}.exm .k{opacity:.7;color:inherit}" +
      ".exq{" + H + "font-size:calc(38px*min(var(--kf,1),1.15));line-height:1.12;color:var(--white)}.exs{display:flex;flex-direction:column;justify-content:space-between;gap:12px}.exs>.exi{flex:1;align-content:center}" +
      ".exi{display:grid;grid-template-columns:64px minmax(0,1fr);gap:8px;background:var(--card);border-radius:var(--r);padding:24px 26px}.exn{" + H + "font-size:28px;line-height:1;color:var(--mark)}.exn .ico{font-size:28px}.exi h3{font-size:1.25em;margin:0 0 6px}.exi p{margin:0}" +
      /* decision */
      ".dq{" + H + "font-size:1.8em;line-height:1.15;color:var(--head);max-width:1060px}.dq span{display:block;font-family:var(--fb);font-weight:700;font-size:11px;letter-spacing:.14em;text-transform:uppercase;opacity:.7;margin-bottom:10px;color:var(--ink)}" +
      ".dop{min-height:0;gap:14px!important;margin-top:24px!important}.dop .c{padding:28px 30px}" +
      ".dop .c.pick{background:var(--cardDark)}.dol{font-size:11px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;margin:0 0 14px;opacity:.75}.dop h3{font-size:1.35em}" +
      ".dra{display:grid;grid-template-columns:1fr 1fr;gap:14px}.dra>div{background:var(--card);border-radius:var(--r);padding:18px 24px}.dra b{display:block;font-size:11px;letter-spacing:.12em;text-transform:uppercase;margin-bottom:6px;opacity:.75}" +
      /* next steps */
      ".nx{display:flex;flex-direction:column;justify-content:center;gap:10px}.nxi{display:grid;grid-template-columns:56px minmax(0,1fr) auto auto;gap:20px;align-items:center;background:var(--card);border-radius:var(--r);padding:20px 26px;flex:1 1 0;max-height:110px}" +
      ".nxn{" + H + "font-size:26px;line-height:1;color:var(--mark)}.nxi.done .nxn{opacity:.45}.nxi.done .nxt{opacity:.6}.nxi.risk .nxn{color:#b42318}.nxi.next .nxn{color:var(--head)}" +
      ".nxt b{display:block;font-size:1.15em}.nxt span{display:block;opacity:.75;font-size:.92em;margin-top:2px}.chip{font-size:.84em;font-weight:700;white-space:nowrap;padding:0 4px}.chip.d{min-width:84px;text-align:right;opacity:.8}" +
      /* scorecard */
      ".sc{display:flex;flex-direction:column;min-height:0;background:var(--card);border-radius:var(--r);padding:22px 30px 10px}.sch,.scr{display:grid;grid-template-columns:minmax(0,1.1fr) 190px minmax(0,1.9fr);gap:24px;align-items:center}" +
      ".sch{font-size:.78em;font-weight:700;letter-spacing:.1em;text-transform:uppercase;opacity:.75;padding:0 0 10px}.scr{flex:1;padding:10px 0;border-top:1px solid var(--rule)}.scr b{font-size:1.1em}.scr span{display:block;font-size:.85em;opacity:.7}" +
      ".rag{display:flex;align-items:center;gap:12px;font-weight:700}.rag i{width:14px;height:14px;border-radius:50%;display:block;flex:0 0 auto}.rg{background:#1a7f37}.ra{background:#d4a017}.rr{background:#b42318}.rn{background:#9aa1ab}" +
      /* risk heat map */
      ".rk{display:grid;grid-template-columns:minmax(0,.85fr) minmax(0,1.15fr);gap:56px;min-height:0}.hmw{display:grid;grid-template-columns:minmax(0,1fr);grid-template-rows:auto minmax(0,1fr) auto;gap:8px}" +
      ".hmy,.hmx{font-weight:700;font-size:.76em;letter-spacing:.1em;text-transform:uppercase;opacity:.75}.hmx{text-align:right}" +
      ".hmg{display:grid;grid-template-columns:repeat(3,1fr);grid-template-rows:repeat(3,1fr);gap:4px}.hm{border-radius:2px;display:flex;flex-wrap:wrap;gap:6px;align-content:center;justify-content:center;padding:6px}.hm.lv1{background:#d6ead9}.hm.lv2{background:#f3e2ad}.hm.lv3{background:#efb9b1}" +
      ".hm b,.rkn{width:30px;height:30px;border-radius:50%;background:var(--dark);color:var(--white);display:flex;align-items:center;justify-content:center;font-size:14px;flex:0 0 auto}" +
      ".rkl{display:flex;flex-direction:column;justify-content:center}.rki{display:flex;gap:16px;align-items:flex-start;padding:14px 0;border-top:1px solid var(--rule)}.rki:last-child{border-bottom:1px solid var(--rule)}.rki b{font-size:1.1em}.rki span{display:block;opacity:.75;font-size:.92em;margin-top:2px}" +
      /* voices: quotes as columns between hairlines */
      ".vo{gap:14px!important;min-height:0}.voi{background:var(--card);border-radius:var(--r);padding:34px 34px;display:flex;flex-direction:column;justify-content:space-between;min-width:0}" +
      ".vom{font-family:var(--fh);font-weight:700;font-size:96px;line-height:.7;color:var(--mark);height:52px}" +
      ".voq{" + H + "font-size:calc(28px*min(var(--kf,1),1.15));line-height:1.25;color:var(--head)}.vow{font-size:.85em;font-weight:700;letter-spacing:.06em;text-transform:uppercase;margin-top:22px;opacity:.7}" +
      /* full image */
      ".ly-image{padding:0;display:block;position:relative}.ly-image .fbi{position:absolute;left:0;top:0;width:1280px;height:720px;object-fit:cover}" +
      ".ly-image .imc{position:absolute;left:56px;bottom:56px;max-width:660px;background:var(--panel);color:var(--onDark);border-radius:var(--r);padding:32px 36px}.ly-image .imc h2{color:var(--headDark);font-size:44px}.ly-image .imc p{margin:12px 0 0;font-size:18px;line-height:1.4}.ly-image .imc .k{color:var(--kDark);opacity:1}" +
      ".ly-image .ims{position:absolute;right:40px;bottom:18px;font-size:11px;color:#fff;background:rgba(0,0,0,.55);padding:3px 8px}" +
      /* markets, people */
      ".mk{min-height:0;gap:14px!important}.mkt{background:var(--card);border-radius:var(--r);padding:24px 26px;min-width:0}.mkh{display:flex;justify-content:space-between;align-items:baseline;gap:8px;padding-right:12px}.mkh h3{" + H + "font-size:1.6em;margin:0 0 8px}" +
      ".mkst{display:flex;align-items:center;gap:8px;font-size:.78em;font-weight:700;letter-spacing:.1em;text-transform:uppercase;opacity:.85;white-space:nowrap}.mkst i{width:9px;height:9px;border-radius:50%;background:#9aa1ab;display:block}" +
      ".mkt.live .mkst i{background:#1a7f37}.mkt.plan .mkst i{background:var(--mark)}.mkt.risk .mkst i{background:#b42318}" +
      ".pe{gap:14px}.pei{display:flex;flex-direction:column;justify-content:space-between;gap:16px;min-width:0;background:var(--card);border-radius:var(--r);padding:28px 28px}.pea{width:72px;height:72px;border-radius:50%;background:var(--tone);color:var(--head);display:flex;align-items:center;justify-content:center;font-family:var(--fh);font-weight:700;font-size:24px}" +
      ".pei h3{font-size:1.25em;margin:0 0 2px}.per{font-size:.8em;font-weight:700;letter-spacing:.08em;text-transform:uppercase;opacity:.7;margin-bottom:8px}" +
      /* sources */
      ".so{margin:0;padding-left:1.4em;font-size:1.15em}.so.two{columns:2;column-gap:48px}.so li{margin:0 0 12px;break-inside:avoid}.so li span{display:block;font-size:.85em;opacity:.7}" +
      ".pg .flow{gap:12px}.pg .arw{display:none}.pg .st2{background:var(--card);border-radius:var(--r);padding:26px 26px}" +
      ".pg .st2.dark{background:var(--cardDark)}.pg .st2 .nm{margin-bottom:20px}.pg .st2.dark .nm{color:var(--white);opacity:.6}.pg .st2 h3{font-size:1.25em;margin:0 0 8px}" +
      ".pg .main>.grid>.c h3{font-size:1.35em;line-height:1.15;margin:4px 0 10px}.pg .main>.grid>.c .tag{margin-bottom:12px}.pg .main>.grid>.c{padding:26px 28px}" +
      ".pg .txc{display:flex;flex-direction:column;justify-content:center;min-width:0}.pg .tx .ld,.pg p.ld{font-family:var(--fhd);font-weight:var(--hw);font-size:1.55em;line-height:1.22;color:var(--head);letter-spacing:-.01em;margin:0 0 18px;max-width:900px}.pg .tx p{margin:0 0 12px}.pg .tx .cta{font-weight:700;color:var(--head);margin-top:6px}" +
      ".pg .vis{min-height:0;display:flex}.pg .vis>*{flex:1}.pg .phx{background:var(--tone);border-radius:var(--r);display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;color:var(--head);font-size:.9em;opacity:.9}.pg .phx .ico{font-size:44px;opacity:.6}" +
      ".pg .tcs{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.1fr);gap:40px;min-height:0}.pg .tcc{display:flex;flex-direction:column;gap:12px;justify-content:center}.pg .tcc>.c{flex:0 1 auto}" +
      ".pg .tcol{display:grid;gap:44px;margin-top:8px!important}.pg .tcol h3{font-size:1.25em;margin:0 0 10px;color:var(--head)}.pg .tcol p{margin:0 0 10px}" +
      ".pg table tr.hrow td{background:var(--cardDark);color:var(--cardDarkInk);font-weight:700}";
  }

  /* ---- export helpers: icons and curved chart plots become PNG at 4x; charts become native PowerPoint charts */
  function rasterSvgs(pages) {
    var jobs = [];
    pages.forEach(function (pg) {
      pg.querySelectorAll('svg').forEach(function (sv) {
        var r = sv.getBoundingClientRect(); if (!r.width || !r.height) return;
        var f = pg.offsetWidth / pg.getBoundingClientRect().width, w = r.width * f, h = r.height * f, col = rgb(getComputedStyle(sv).color);
        var c = sv.cloneNode(true); c.setAttribute('width', w); c.setAttribute('height', h); c.setAttribute('style', 'color:#' + (col ? col.hex : '000000'));
        if (!c.getAttribute('xmlns')) c.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
        var url = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(new XMLSerializer().serializeToString(c).replace(/currentColor/g, '#' + (col ? col.hex : '000000')));
        jobs.push(new Promise(function (res) {
          var im = new Image(); im.onload = function () { try { var k = 4, cv = document.createElement('canvas'); cv.width = Math.max(1, Math.round(w * k)); cv.height = Math.max(1, Math.round(h * k)); cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height); sv._png = cv.toDataURL('image/png'); } catch (e) { } res(); };
          im.onerror = function () { res(); }; im.src = url;
        }));
      });
    });
    return Promise.all(jobs);
  }
  /* layout critic: fill, repetition, family spread, card share, small text */
  function critique(pages, specs) {
    var out = [], names = specs.map(function (s) { return s ? (s.html != null ? 'html' : s.body ? 'page' : (s.t || 'grid')) : 'grid'; }), fam = names.map(function (n) { return FAMILY[n] || 'cards'; });
    var content = [], run = 1;
    pages.forEach(function (pg, i) {
      var nm = names[i];
      if (!/^(cover|title|closing|section|statement|quote|image|bignum)$/.test(nm)) content.push(i);
      if (i && nm === names[i - 1] && FAMILY[nm] !== 'open') { run++; if (run === 3) out.push('Slides ' + (i - 1) + '-' + (i + 1) + ' use the same layout (' + nm + ')'); } else run = 1;
      var main = pg.querySelector('.main'); if (main && content.indexOf(i) > -1 && pg._fill != null && pg._fill < 0.6) out.push('Slide ' + (i + 1) + ' is only ' + Math.round(pg._fill * 100) + '% filled');
      var small = 0; pg.querySelectorAll('.main p,.main li,.main td,.main span,.main div').forEach(function (e) { if (e.childNodes.length && e.firstChild.nodeType === 3 && e.textContent.trim() && parseFloat(getComputedStyle(e).fontSize) < 11) small++; });
      if (small > 2) out.push('Slide ' + (i + 1) + ' has text below 11 px');
    });
    var cards = fam.filter(function (f) { return f === 'cards'; }).length, families = fam.filter(function (f, j) { return f !== 'open' && fam.indexOf(f) === j; }).length;
    if (pages.length >= 6 && cards / pages.length > 0.4) out.push(Math.round(100 * cards / pages.length) + '% of slides are card layouts (aim for 40% or less)');
    if (content.length >= 7 && families < 4) out.push('Only ' + families + ' layout families used (aim for 4 or more)');
    var since = 0; names.forEach(function (nm) { since = BREATHER[nm] ? 0 : since + 1; if (since === 6) out.push('Six slides in a row without a breather (statement, big number, quote or image)'); });
    return { warnings: out, layouts: names, families: families };
  }

  /* fit: shrink body (and headline) until nothing overflows */
  function fit(pg) {
    var main = pg.querySelector('.main'); if (!main) return [];
    var warn = [], kf = 1, kh = 1, i;
    function over() {
      if (main.scrollHeight > main.clientHeight + 1) return true;
      var els = main.querySelectorAll('.c,.st2,.it'); for (i = 0; i < els.length; i++) { if (els[i].scrollHeight > els[i].clientHeight + 1) return true; }
      return false;
    }
    var h2 = pg.querySelector('h2');
    while (h2 && h2.offsetHeight / (parseFloat(getComputedStyle(h2).lineHeight) || 40) > 2.2 && kh > 0.72) { kh -= 0.04; pg.style.setProperty('--kh', kh); }
    while (over() && kf > 0.7) { kf -= 0.04; pg.style.setProperty('--kf', kf.toFixed(2)); }
    if (over()) warn.push('content does not fit - split this slide');
    else if (kf < 0.95) warn.push('text reduced to ' + Math.round(kf * 100) + '%');
    /* grow: when there is plenty of room, text grows (up to 140%, about 16 pt body) before blocks stretch */
    if (kf >= 1 && !pg.classList.contains('nogrow')) {
      pg.classList.add('measure');
      var natural = function () { var u = 0; for (var j = 0; j < main.children.length; j++) u += main.children[j].offsetHeight + (j ? 12 : 0); return u; };
      while (kf < 1.5 && natural() < main.clientHeight * 0.8 && !over()) { kf += 0.05; pg.style.setProperty('--kf', kf.toFixed(2)); }
      if (over() || natural() > main.clientHeight) { kf -= 0.05; pg.style.setProperty('--kf', kf.toFixed(2)); }
      pg.classList.remove('measure');
    }
    /* fill: when content stops well short of the bottom, the last grid or row grows to use the slide */
    if (!over() && !pg.classList.contains('nofill') && main.lastElementChild) {
      var kids = main.children, grow = null, used = 0;
      for (i = 0; i < kids.length; i++) used += kids[i].offsetHeight + (i ? 12 : 0);
      for (i = kids.length - 1; i >= 0; i--) { if (/(^|\s)(grid|row|fillx)(\s|$)/.test(kids[i].className)) { grow = kids[i]; break; } }
      if (grow && main.clientHeight - used > 56) { grow.style.flex = '1 1 auto'; if (over()) grow.style.flex = ''; }
      else if (!grow && main.clientHeight - used > 56) { var lst = main.lastElementChild; if (/(^|\s)(flow|tl)(\s|$)/.test(lst.className)) { lst.style.marginTop = 'auto'; lst.style.marginBottom = 'auto'; } }
      pg._fill = Math.min(1, (grow && grow.style.flex ? main.clientHeight : used) / Math.max(1, main.clientHeight));
    }
    return warn;
  }

  /* ------------------------------------------------------------------ scene walker (shared by PPTX and PDF) */
  var INLINE = { B: 1, STRONG: 1, EM: 1, I: 0, BR: 1, SPAN: 1, A: 1, SUP: 1, SUB: 1 };
  function isLeaf(el) {
    if (!el.textContent.trim()) return false;
    for (var i = 0; i < el.children.length; i++) {
      var c = el.children[i];
      if (!INLINE[c.tagName] || (c.tagName === 'SPAN' && /^(block|flex|grid)/.test(getComputedStyle(c).display) && !c.classList.contains('tag'))) return false;
    }
    return true;
  }
  /* collects drawable items in page px (1280 or 794 wide) */
  function scene(pg, opt) {
    var R0 = pg.getBoundingClientRect(), W = pg.offsetWidth, f = W / R0.width, items = [];
    function bx(r) { return { x: (r.left - R0.left) * f, y: (r.top - R0.top) * f, w: r.width * f, h: r.height * f }; }
    function bgOf(el) {
      for (var e = el; e && e !== pg.parentElement; e = e.parentElement) { var c = rgb(getComputedStyle(e).backgroundColor); if (c && c.a > 0.5) return c.hex; if (e === pg) break; }
      return 'FFFFFF';
    }
    function style(el) {
      var cs = getComputedStyle(el), fs = parseFloat(cs.fontSize), col = rgb(cs.color) || { hex: '000000', a: 1 }, op = 1;
      for (var e = el; e && e !== pg; e = e.parentElement) op *= parseFloat(getComputedStyle(e).opacity);
      var a = col.a * op, hex = a < 0.99 ? blendHex(col.hex, bgOf(el), a) : col.hex;
      return { fs: fs, color: hex, bold: parseInt(cs.fontWeight, 10) >= 600, head: /MMS Head/.test(cs.fontFamily), up: cs.textTransform === 'uppercase', ls: parseFloat(cs.letterSpacing) || 0, lh: cs.lineHeight === 'normal' ? fs * 1.2 : parseFloat(cs.lineHeight), align: cs.textAlign };
    }
    function runs(el, st0) {
      var out = [];
      (function rec(node, bold) {
        node.childNodes.forEach(function (ch) {
          if (ch.nodeType === 3) { var t = ch.textContent.replace(/\s+/g, ' '), ps = (ch.parentElement === el || (el.childNodes && !el.nodeType && ch.parentElement && Array.prototype.indexOf.call(el.childNodes, ch) > -1)) ? st0 : style(ch.parentElement); var tg = ch.parentElement.classList.contains('tag') ? rgb(getComputedStyle(ch.parentElement).backgroundColor) : null; var la = ch.parentElement.closest && ch.parentElement.closest('a[href]'); if (t) out.push({ text: ps.up ? t.toUpperCase() : t, bold: bold || ps.bold, color: ps.color, fs: ps.fs, ls: ps.ls, hl: tg ? tg.hex : null, href: la ? la.href : null }); }
          else if (ch.tagName === 'BR') out.push({ br: true });
          else if (ch.nodeType === 1) rec(ch, bold || parseInt(getComputedStyle(ch).fontWeight, 10) >= 600);
        });
      })(el, st0.bold);
      if (out.length && out[0].text) out[0].text = out[0].text.replace(/^\s+/, '');
      var l = out[out.length - 1]; if (l && l.text) l.text = l.text.replace(/\s+$/, '');
      return out;
    }
    /* exact word boxes as laid out by the browser */
    function words(el) {
      var out = [], rng = document.createRange();
      (function rec(node) {
        node.childNodes.forEach(function (ch) {
          if (ch.nodeType === 3) {
            var st = style(ch.parentElement), txt = ch.textContent, re = /\S+/g, m, la = ch.parentElement.closest && ch.parentElement.closest('a[href]');
            if (la && /^https?:/.test(la.href)) st = Object.assign({}, st, { href: la.href });
            while ((m = re.exec(txt))) {
              rng.setStart(ch, m.index); rng.setEnd(ch, m.index + m[0].length);
              var rs = rng.getClientRects(); if (!rs.length) continue;
              if (rs.length === 1) { out.push(Object.assign({ t: st.up ? m[0].toUpperCase() : m[0] }, bx(rs[0]), st)); continue; }
              for (var k = 0, start = m.index; k < m[0].length; k++) { /* word split across lines: per character */
                rng.setStart(ch, m.index + k); rng.setEnd(ch, m.index + k + 1); var r1 = rng.getClientRects()[0]; if (!r1) continue;
                out.push(Object.assign({ t: st.up ? m[0][k].toUpperCase() : m[0][k] }, bx(r1), st));
              }
            }
          } else if (ch.nodeType === 1 && getComputedStyle(ch).display !== 'none') rec(ch);
        });
      })(el);
      return out;
    }
    function addBox(el, cs) {
      var fill = rgb(cs.backgroundColor), r = el.getBoundingClientRect(); if (!r.width || !r.height) return;
      var b = bx(r), rad = parseFloat(cs.borderTopLeftRadius) || 0;
      var round = /%/.test(cs.borderTopLeftRadius) ? parseFloat(cs.borderTopLeftRadius) >= 50 : rad * 2 >= Math.min(b.w, b.h) - 1, ell = round && Math.abs(b.w - b.h) < 2;
      if (fill) items.push({ k: 'box', b: b, fill: fill.hex, a: fill.a, r: ell ? 0 : Math.min(rad, b.h / 2), ell: ell });
      ['Top', 'Right', 'Bottom', 'Left'].forEach(function (side) {
        var w = parseFloat(cs['border' + side + 'Width']), c = rgb(cs['border' + side + 'Color']);
        if (!(w > 0) || !c || cs['border' + side + 'Style'] === 'none') return;
        var lw = w, x1 = b.x, y1 = b.y, x2 = b.x + b.w, y2 = b.y;
        if (side === 'Bottom') { y1 = y2 = b.y + b.h - lw / 2; } else if (side === 'Top') { y1 = y2 = b.y + lw / 2; }
        else { x1 = x2 = side === 'Left' ? b.x + lw / 2 : b.x + b.w - lw / 2; y1 = b.y; y2 = b.y + b.h; }
        items.push({ k: 'line', x1: x1, y1: y1, x2: x2, y2: y2, w: lw, color: c.hex });
      });
    }
    /* loose text inside a block that also has block children (e.g. <div class="c"><h3>..</h3>text</div>) */
    function anon(el, nodes) {
      if (!nodes.length || !nodes.some(function (n) { return n.textContent.trim(); })) return;
      var rg = document.createRange(); rg.setStartBefore(nodes[0]); rg.setEndAfter(nodes[nodes.length - 1]);
      var r = rg.getBoundingClientRect(); if (!r.width) return;
      var cs = getComputedStyle(el), eb = bx(el.getBoundingClientRect()), pl = parseFloat(cs.paddingLeft), pr = parseFloat(cs.paddingRight), b = bx(r);
      var st = style(el), ps = { childNodes: nodes };
      var x0 = Math.max(eb.x + pl, b.x - 1), it = { k: 'text', el: el, b: { x: x0, y: b.y, w: eb.x + eb.w - pr - x0, h: b.h }, st: st, runs: runs(ps, st) };
      if (opt.words) it.words = words(ps);
      nodes.forEach(function (n) { if (n.nodeType === 1 && n.classList.contains('tag')) { var tcs = getComputedStyle(n), tf = rgb(tcs.backgroundColor); if (tf) items.push({ k: 'box', b: bx(n.getBoundingClientRect()), fill: tf.hex, a: 1, r: parseFloat(tcs.borderTopLeftRadius), pill: true }); } });
      items.push(it);
    }
    function inlineNode(n) {
      if (n.nodeType === 3) return true;
      if (n.nodeType !== 1 || !INLINE[n.tagName]) return false;
      return !/^(block|flex|grid|list-item|table)/.test(getComputedStyle(n).display);
    }
    (function walk(el) {
      var group = [];
      Array.prototype.forEach.call(el.childNodes, function (ch) {
        if (inlineNode(ch)) { group.push(ch); return; }
        anon(el, group); group = [];
        if (ch.nodeType !== 1) return;
        var cs = getComputedStyle(ch); if (cs.display === 'none' || cs.visibility === 'hidden') return;
        if (opt.nativeChart && ch.classList && ch.classList.contains('ch') && ch.getAttribute('data-chart')) { try { items.push({ k: 'chart', b: bx(ch.getBoundingClientRect()), spec: JSON.parse(ch.getAttribute('data-chart')), el: ch }); return; } catch (e) { } }
        if (ch.tagName && ch.tagName.toLowerCase() === 'svg') { if (ch._png) items.push({ k: 'svg', b: bx(ch.getBoundingClientRect()), png: ch._png }); return; }
        if (ch.tagName === 'IMG') { if (ch.naturalWidth) items.push({ k: 'img', b: bx(ch.getBoundingClientRect()), el: ch, cover: cs.objectFit === 'cover', r: parseFloat(cs.borderTopLeftRadius) || 0 }); return; }
        if (ch.classList.contains('ln')) { var lb = bx(ch.getBoundingClientRect()), lc = rgb(cs.backgroundColor) || { hex: '000000' }; items.push({ k: 'line', x1: lb.x, y1: lb.y + lb.h / 2, x2: lb.x + lb.w, y2: lb.y + lb.h / 2, w: Math.max(lb.h, 0.75), color: blendHex(lc.hex, bgOf(ch), parseFloat(cs.opacity) || 1) }); return; }
        if (opt.nativeTable && ch.tagName === 'TABLE') { items.push({ k: 'table', el: ch, b: bx(ch.getBoundingClientRect()) }); return; }
        addBox(ch, cs);
        if (opt.nativeList && ch.tagName === 'UL') { items.push({ k: 'list', el: ch, b: bx(ch.getBoundingClientRect()) }); return; }
        if (isLeaf(ch)) {
          var st = style(ch), pl = parseFloat(cs.paddingLeft), pr = parseFloat(cs.paddingRight), pt = parseFloat(cs.paddingTop), pb = parseFloat(cs.paddingBottom), b = bx(ch.getBoundingClientRect());
          var ib = { x: b.x + pl, y: b.y + pt, w: b.w - pl - pr, h: b.h - pt - pb };
          var it = { k: 'text', el: ch, b: ib, st: st, runs: runs(ch, st) };
          if (opt.words) it.words = words(ch);
          /* inline tags inside a text block become pills */
          ch.querySelectorAll('.tag').forEach(function (tg) { var tcs = getComputedStyle(tg), tf = rgb(tcs.backgroundColor); if (tf) items.push({ k: 'box', b: bx(tg.getBoundingClientRect()), fill: tf.hex, a: 1, r: parseFloat(tcs.borderTopLeftRadius), pill: true }); });
          items.push(it); return;
        }
        walk(ch);
      });
      anon(el, group);
    })(pg);
    var bgc = rgb(getComputedStyle(pg).backgroundColor);
    return { w: W, h: pg.offsetHeight, bg: bgc ? bgc.hex : 'FFFFFF', items: items, f: f };
  }

  /* image element -> data URL (cropped for object-fit: cover) */
  function imgData(it) {
    var el = it.el, src = el.currentSrc || el.src;
    if (/^data:/.test(src) && !it.cover) return { data: src, type: /image\/jpe?g/.test(src) ? 'JPEG' : 'PNG' };
    try {
      var nw = el.naturalWidth, nh = el.naturalHeight, bw = it.b.w, bh = it.b.h, sx = 0, sy = 0, sw = nw, sh = nh;
      if (it.cover) { var s = Math.max(bw / nw, bh / nh); sw = bw / s; sh = bh / s; sx = (nw - sw) / 2; sy = (nh - sh) / 2; }
      var c = document.createElement('canvas'), sc = Math.min(2, 1600 / Math.max(bw, 1)); c.width = Math.round(bw * sc); c.height = Math.round(bh * sc);
      c.getContext('2d').drawImage(el, sx, sy, sw, sh, 0, 0, c.width, c.height);
      var jp = /jpe?g/i.test(src) || it.cover; return { data: c.toDataURL(jp ? 'image/jpeg' : 'image/png', 0.9), type: jp ? 'JPEG' : 'PNG' };
    } catch (e) { return null; }
  }

  /* ------------------------------------------------------------------ PPTX */
  function numFmt(u) { if (!u) return 'General'; if (u === '%') return '0"%"'; if (/^[$£€]/.test(u)) return '"' + u + '"#,##0'; return 'General" ' + u.replace(/"/g, '') + '"'; }
  function nativeChart(p, S, it, T, BF, B) {
    var c = it.spec, ty = c.type || 'column', pal = palette(T).map(function (x) { return x.replace('#', ''); }), ink = (rgb(getComputedStyle(it.el).color) || { hex: '333333' }).hex, round = ty === 'doughnut' || ty === 'pie';
    var data = c.series.map(function (sr) { return { name: sr.name || ' ', labels: c.labels, values: sr.values.map(function (v) { return +v || 0; }) }; });
    var o = Object.assign(B(it.b), { chartColors: c.series.length === 1 && !round ? pal.slice(0, 1) : pal, showValue: !round, dataLabelFontFace: BF, dataLabelFontSize: 11, dataLabelColor: ink, dataLabelFormatCode: round ? '0%' : numFmt(c.unit),
      catAxisLabelFontFace: BF, catAxisLabelFontSize: 11, catAxisLabelColor: ink, valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, valAxisLineShow: false,
      showLegend: c.series.length > 1 || round, legendPos: round ? 'r' : 't', legendFontFace: BF, legendFontSize: 11, legendColor: ink });
    var M = { column: [p.ChartType.bar, { barDir: 'col', barGapWidthPct: 60 }], bar: [p.ChartType.bar, { barDir: 'bar', catAxisOrientation: 'maxMin', barGapWidthPct: 50 }], stacked: [p.ChartType.bar, { barDir: 'col', barGrouping: 'stacked', barGapWidthPct: 60 }],
      line: [p.ChartType.line, { lineSize: 3, lineDataSymbol: 'circle', lineDataSymbolSize: 8 }], area: [p.ChartType.area, {}], doughnut: [p.ChartType.doughnut, { holeSize: 60, showPercent: true, dataLabelColor: 'FFFFFF' }], pie: [p.ChartType.pie, { showPercent: true, dataLabelColor: 'FFFFFF' }] }[ty] || [p.ChartType.bar, { barDir: 'col' }];
    S.addChart(M[0], data, Object.assign(o, M[1]));
  }
  /* slide masters, so people can add on-brand slides in PowerPoint */
  function masters(p, pages, T, HF, BF, IN) {
    var hx = function (c) { return String(c || '#FFFFFF').replace('#', ''); }, logos = [], f, ref = null;
    pages.some(function (pg) { var ft = pg.querySelector('.ft'); if (ft && !pg.classList.contains('dark')) { ref = pg; return true; } return false; });
    if (ref) { f = ref.offsetWidth / ref.getBoundingClientRect().width; var R0 = ref.getBoundingClientRect(); ref.querySelectorAll('.ft img').forEach(function (im) { var r = im.getBoundingClientRect(); logos.push({ image: { data: im.src.replace(/^data:/, ''), x: (r.left - R0.left) * f * IN, y: (r.top - R0.top) * f * IN, w: r.width * f * IN, h: r.height * f * IN } }); }); }
    var title = { placeholder: { options: { name: 'title', type: 'title', x: 56 * IN, y: 44 * IN, w: 1168 * IN, h: 56 * IN, fontFace: HF, fontSize: 25.5, color: hx(T.v.head), bold: true, margin: 0, valign: 'top' }, text: '' } };
    var body = { placeholder: { options: { name: 'body', type: 'body', x: 56 * IN, y: 130 * IN, w: 1168 * IN, h: 480 * IN, fontFace: BF, fontSize: 14, color: hx(T.v.ink), margin: 0, valign: 'top' }, text: '' } };
    var num = { x: 620 * IN, y: 676 * IN, w: 40 * IN, h: 20 * IN, fontFace: BF, fontSize: 8, color: hx(T.v.ink), align: 'center' };
    p.defineSlideMaster({ title: T.name + ' content', background: { color: hx(T.v.main) }, objects: logos.concat([title, body]), slideNumber: num });
    p.defineSlideMaster({ title: T.name + ' blank', background: { color: hx(T.v.main) }, objects: logos.slice(), slideNumber: num });
    p.defineSlideMaster({ title: T.name + ' statement', background: { color: hx(T.v.dark) }, objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 56 * IN, y: 220 * IN, w: 1040 * IN, h: 240 * IN, fontFace: HF, fontSize: 40, color: hx(T.v.headDark), bold: true, margin: 0, valign: 'middle' }, text: '' } }] });
  }
  function toPptx(pages, cfg, T) {
    return Promise.all([loadScript(VENDOR.pptx, function () { return typeof PptxGenJS !== 'undefined'; }), rasterSvgs(pages)]).then(function () {
      var safe = cfg.font === 'safe' || cfg.font === 'Arial', HF = safe ? 'Arial' : T.head, BF = safe ? 'Arial' : T.body;
      var p = new PptxGenJS(); p.layout = 'LAYOUT_WIDE'; p.title = cfg.title || 'Deck'; p.company = T.agency || ''; p.author = cfg.author || '';
      var IN = 13.333 / 1280, PT = 0.75;
      try { masters(p, pages, T, HF, BF, IN); } catch (e) { if (window.console) console.warn('HC masters skipped:', e && e.message); }
      pages.forEach(function (pg, idx) {
        var sc = scene(pg, { nativeList: true, nativeTable: true, nativeChart: cfg.nativeCharts !== false }), S = p.addSlide();
        S.background = { color: sc.bg };
        function B(b) { return { x: b.x * IN, y: b.y * IN, w: b.w * IN, h: b.h * IN }; }
        function topt(st) { return { fontFace: st.head ? HF : BF, fontSize: Math.round(st.fs * PT * 10) / 10, color: st.color, bold: st.bold, charSpacing: st.ls ? Math.round(st.ls * PT * 10) / 10 : undefined }; }
        /* paragraph-level options go on the first run of each paragraph only (PptxGenJS writes a pPr per run otherwise) */
        function paras(rs, pp) {
          var start = true; return rs.map(function (r) { var o = Object.assign({}, r.options); if (pp.align) o.align = pp.align; if (start) Object.assign(o, pp); start = !!o.breakLine; return { text: r.text, options: o }; });
        }
        function pruns(rs, base) { var out = []; rs.forEach(function (r) { if (r.br) { if (out.length) out[out.length - 1].options.breakLine = true; return; } out.push(prun(r, base)); }); return out; }
        function prun(r, base) { var o = Object.assign({}, base, { bold: r.bold, color: r.color || base.color, fontSize: r.fs ? Math.round(r.fs * PT * 10) / 10 : base.fontSize, charSpacing: r.ls ? Math.round(r.ls * PT * 10) / 10 : undefined }); if (r.hl) { o.highlight = r.hl; } if (r.href && /^https?:/.test(r.href)) { o.hyperlink = { url: r.href }; } return { text: r.hl ? '\u00A0' + r.text + '\u00A0' : r.text, options: o }; }
        sc.items.forEach(function (it) {
          if (it.k === 'box') {
            if (it.pill) return;
            var o = Object.assign(B(it.b), { fill: { color: it.fill, transparency: Math.round((1 - it.a) * 100) }, line: { type: 'none' } });
            if (it.ell) S.addShape(p.ShapeType.ellipse, o); else if (it.r > 0.5) S.addShape(p.ShapeType.roundRect, Object.assign(o, { rectRadius: Math.min(it.r, it.b.h / 2) * IN })); else S.addShape(p.ShapeType.rect, o);
          } else if (it.k === 'line') {
            var x = Math.min(it.x1, it.x2), y = Math.min(it.y1, it.y2);
            S.addShape(p.ShapeType.line, { x: x * IN, y: y * IN, w: Math.max(Math.abs(it.x2 - it.x1), 0.01) * IN, h: Math.abs(it.y2 - it.y1) * IN, line: { color: it.color, width: Math.max(it.w * PT, 0.5) } });
          } else if (it.k === 'img') {
            var d = imgData(it); if (d) S.addImage(Object.assign(B(it.b), { data: d.data.replace(/^data:/, ''), rounding: false }));
          } else if (it.k === 'svg') {
            S.addImage(Object.assign(B(it.b), { data: it.png.replace(/^data:/, '') }));
          } else if (it.k === 'chart') {
            try { nativeChart(p, S, it, T, BF, B); } catch (e) { if (window.console) console.warn('HC chart fell back:', e && e.message); S.addText('Chart: see PDF', Object.assign(B(it.b), { fontFace: BF, fontSize: 12 })); }
          } else if (it.k === 'text') {
            var st = it.st, b = Object.assign({}, it.b), one = it.b.h < st.lh * 1.5, right = /right|end/.test(st.align), center = st.align === 'center';
            /* single lines get room to breathe so a wider fallback font never wraps */
            if (one && !center) { if (right) { b.x -= b.w * 0.25; b.w *= 1.25; } else b.w = Math.max(b.w * 1.25, b.w + 40); } else if (!center) b.w = b.w * 1.03;
            var al = center ? 'center' : right ? 'right' : 'left';
            S.addText(paras(pruns(it.runs, topt(st)), { align: al, lineSpacing: Math.round(st.lh * PT * 10) / 10 }), Object.assign(B(b), { margin: 0, valign: 'top', align: al, fit: 'none', wrap: true }));
          } else if (it.k === 'list') {
            var lis = it.el.querySelectorAll(':scope > li'), all = [];
            lis.forEach(function (li, i) {
              var sp = li.querySelector('span') || li;
              var cs = getComputedStyle(sp), fs = parseFloat(cs.fontSize), col = rgb(cs.color);
              var base = { fontFace: BF, fontSize: Math.round(fs * PT * 10) / 10, color: col ? col.hex : '000000', align: 'left' }, lsp = Math.round(parseFloat(cs.lineHeight) * PT * 10) / 10;
              var rs = [];
              (function rec(node, bold) { node.childNodes.forEach(function (ch) { if (ch.nodeType === 3) { if (ch.textContent) rs.push({ text: ch.textContent.replace(/\s+/g, ' '), options: Object.assign({}, base, { bold: bold }) }); } else if (ch.tagName === 'BR') rs.push({ text: '', options: { breakLine: true } }); else rec(ch, bold || parseInt(getComputedStyle(ch).fontWeight, 10) >= 600); }); })(sp, parseInt(cs.fontWeight, 10) >= 600);
              if (!rs.length) return;
              rs[0].text = rs[0].text.replace(/^\s+/, ''); rs[0].options = Object.assign({}, rs[0].options, { bullet: { indent: Math.max(parseFloat(getComputedStyle(li).paddingLeft) * PT, 8) }, paraSpaceAfter: Math.round(parseFloat(getComputedStyle(li).marginBottom) * PT), lineSpacing: lsp, align: 'left' });
              if (i < lis.length - 1) rs[rs.length - 1].options = Object.assign({}, rs[rs.length - 1].options, { breakLine: true });
              all = all.concat(rs);
            });
            var lb = Object.assign({}, it.b); lb.w *= 1.03;
            S.addText(all, Object.assign(B(lb), { margin: 0, valign: 'top', fit: 'none', wrap: true }));
          } else if (it.k === 'table') {
            var tb = it.el, colW = [], rows = [];
            Array.prototype.forEach.call(tb.rows[0].cells, function (c) { colW.push(c.getBoundingClientRect().width * sc.f * IN); });
            Array.prototype.forEach.call(tb.rows, function (tr) {
              rows.push(Array.prototype.map.call(tr.cells, function (td) {
                var cs = getComputedStyle(td), fs = parseFloat(cs.fontSize), col = rgb(cs.color), fl = rgb(cs.backgroundColor) || rgb(getComputedStyle(tb).backgroundColor) || { hex: 'FFFFFF' };
                var bw = parseFloat(cs.borderBottomWidth), bc = rgb(cs.borderBottomColor), nb = { type: 'none' };
                var base = { fontFace: BF, fontSize: Math.round(fs * PT * 10) / 10, color: col ? col.hex : '000000' }, rs = [];
                (function rec(node, bold) { node.childNodes.forEach(function (ch) { if (ch.nodeType === 3) { if (ch.textContent.trim() || rs.length) rs.push({ text: ch.textContent.replace(/\s+/g, ' '), options: Object.assign({}, base, { bold: bold }) }); } else if (ch.tagName === 'BR') rs.push({ text: '', options: { breakLine: true } }); else rec(ch, bold || parseInt(getComputedStyle(ch).fontWeight, 10) >= 600); }); })(td, parseInt(cs.fontWeight, 10) >= 600);
                var pad = function (v) { return Math.max(1, parseFloat(v) * PT); };
                return { text: rs.length ? rs : '', options: Object.assign({}, base, { fill: { color: fl.hex }, valign: 'top', margin: [pad(cs.paddingTop), pad(cs.paddingRight), pad(cs.paddingBottom), pad(cs.paddingLeft)], border: [nb, nb, bw > 0 && bc ? { type: 'solid', pt: 0.75, color: bc.hex } : nb, nb] }) };
              }));
            });
            S.addTable(rows, Object.assign(B(it.b), { colW: colW, autoPage: false }));
          }
        });
        var spec = (cfg._slides || [])[idx]; if (spec && spec.notes) S.addNotes(String(spec.notes));
      });
      return p.write({ outputType: 'arraybuffer' }).then(cleanPptx);
    });
  }
  /* keep one <a:pPr> per paragraph (valid OOXML; LibreOffice and Keynote honour bullets/spacing) */
  function cleanPptx(buf) {
    if (typeof JSZip === 'undefined') return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
    return JSZip.loadAsync(buf).then(function (z) {
      var jobs = []; z.forEach(function (path, f) {
        if (!/^ppt\/slides\/slide\d+\.xml$/.test(path)) return;
        jobs.push(f.async('string').then(function (x) {
          x = x.replace(/<a:p>([\s\S]*?)<\/a:p>/g, function (m, inner) {
            var i = 0; inner = inner.replace(/<a:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:pPr>)/g, function (pp, off) { return off === 0 && i++ === 0 ? pp : ''; });
            return '<a:p>' + inner + '</a:p>';
          });
          z.file(path, x);
        }));
      });
      return Promise.all(jobs).then(function () { return z.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' }); });
    });
  }

  /* ------------------------------------------------------------------ PDF (vector, fonts embedded, browser line breaks) */
  function toPdf(pages, cfg, T, size) {
    return Promise.all([loadScript(VENDOR.jspdf, function () { return window.jspdf && window.jspdf.jsPDF; }), fontB64(T.files.r, T), fontB64(T.files.b, T), fontB64(T.files.h, T), rasterSvgs(pages)]).then(function (res) {
      var W = size.w, H = size.h, PT = 0.75, doc = new window.jspdf.jsPDF({ unit: 'pt', format: [W * PT, H * PT], orientation: W > H ? 'landscape' : 'portrait', compress: true });
      doc.addFileToVFS('r.ttf', res[1]); doc.addFont('r.ttf', 'MB', 'normal'); doc.addFileToVFS('b.ttf', res[2]); doc.addFont('b.ttf', 'MB', 'bold'); doc.addFileToVFS('h.ttf', res[3]); doc.addFont('h.ttf', 'MH', 'bold');
      doc.setProperties({ title: cfg.title || '', author: cfg.author || '', creator: 'Health Companions studio ' + VERSION });
      function hx(h) { return [parseInt(h.substr(0, 2), 16), parseInt(h.substr(2, 2), 16), parseInt(h.substr(4, 2), 16)]; }
      pages.forEach(function (pg, i) {
        if (i) doc.addPage([W * PT, H * PT], W > H ? 'landscape' : 'portrait');
        var sc = scene(pg, { words: true });
        doc.setFillColor.apply(doc, hx(sc.bg)); doc.rect(0, 0, W * PT, H * PT, 'F');
        sc.items.forEach(function (it) {
          if (it.k === 'box') {
            var b = it.b; doc.setFillColor.apply(doc, hx(it.fill));
            if (it.a < 0.99) doc.setGState(new doc.GState({ opacity: it.a }));
            if (it.ell) doc.ellipse((b.x + b.w / 2) * PT, (b.y + b.h / 2) * PT, b.w / 2 * PT, b.h / 2 * PT, 'F');
            else if (it.r > 0.5) { var r = Math.min(it.r, b.h / 2, b.w / 2) * PT; doc.roundedRect(b.x * PT, b.y * PT, b.w * PT, b.h * PT, r, r, 'F'); }
            else doc.rect(b.x * PT, b.y * PT, b.w * PT, b.h * PT, 'F');
            if (it.a < 0.99) doc.setGState(new doc.GState({ opacity: 1 }));
          } else if (it.k === 'line') {
            doc.setDrawColor.apply(doc, hx(it.color)); doc.setLineWidth(it.w * PT); doc.line(it.x1 * PT, it.y1 * PT, it.x2 * PT, it.y2 * PT);
          } else if (it.k === 'img') {
            var d = imgData(it); if (d) try { doc.addImage(d.data, d.type, it.b.x * PT, it.b.y * PT, it.b.w * PT, it.b.h * PT, undefined, 'FAST'); } catch (e) { }
          } else if (it.k === 'svg') {
            try { doc.addImage(it.png, 'PNG', it.b.x * PT, it.b.y * PT, it.b.w * PT, it.b.h * PT, undefined, 'FAST'); } catch (e) { }
          } else if (it.k === 'text') {
            it.words.forEach(function (w) {
              doc.setFont(w.head ? 'MH' : 'MB', w.head || w.bold ? 'bold' : 'normal'); doc.setFontSize(w.fs * PT); doc.setTextColor.apply(doc, hx(w.color));
              var content = T.asc * w.fs + T.desc * w.fs, base = w.y + (w.h - content) / 2 + T.asc * w.fs;
              doc.text(w.t, w.x * PT, base * PT, { baseline: 'alphabetic', charSpace: w.ls ? w.ls * PT : 0 });
              if (w.href) try { doc.link(w.x * PT, w.y * PT, w.w * PT, w.h * PT, { url: w.href }); } catch (e) { }
            });
          }
        });
      });
      return doc.output('blob');
    });
  }

  /* ------------------------------------------------------------------ DOCX */
  function toDocx(cfg, T) {
    return loadScript(VENDOR.docx, function () { return typeof docx !== 'undefined'; }).then(function () {
      var D = docx, V = T.v, safe = cfg.font === 'safe' || cfg.font === 'Arial', HF = safe ? 'Arial' : T.head, BF = safe ? 'Arial' : T.body;
      var INK = V.ink.slice(1), HEAD = V.head.slice(1), MUTED = V.muted.slice(1), DARK = V.dark.slice(1), SOFT = V.cardSoft.slice(1), ACC = V.accent.slice(1), RULE = V.rule.slice(1);
      var numRefs = [], kids = [], FULL = 9638;
      function rs(text, o) {
        o = o || {}; var out = [];
        String(text == null ? '' : text).split(/(\*\*.+?\*\*|\[\[.+?\]\]|\n)/).forEach(function (p) {
          if (!p) return; if (p === '\n') { out.push(new D.TextRun({ break: 1 })); return; }
          var b = /^\*\*(.+)\*\*$/.exec(p), tg = /^\[\[(.+)\]\]$/.exec(p);
          if (tg) { out.push(new D.TextRun({ text: ' ' + tg[1].toUpperCase() + ' ', bold: true, font: BF, size: 16, color: 'FFFFFF', shading: { type: D.ShadingType.CLEAR, fill: DARK, color: 'auto' } })); out.push(new D.TextRun({ text: ' ', font: BF })); return; }
          out.push(new D.TextRun({ text: b ? b[1] : p, bold: !!b || !!o.bold, font: o.font || BF, color: o.color || INK, size: o.size || 21, italics: !!o.italics }));
        });
        return out;
      }
      function P(text, o) { o = o || {}; return new D.Paragraph(Object.assign({ children: rs(text, o.run), spacing: { before: o.before || 0, after: o.after == null ? 120 : o.after, line: o.line || 276 } }, o.p || {})); }
      var thin = { style: D.BorderStyle.SINGLE, size: 4, color: RULE }, none = { style: D.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
      var noB = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
      function bulletsP(list, ref) { arr(list).forEach(function (t) { kids.push(new D.Paragraph({ children: rs(t), numbering: { reference: ref || 'mm-bul', level: 0 }, spacing: { after: 60, line: 276 } })); }); }
      function tbl(t) {
        var cols = arr(t.cols), n = cols.length || (arr(t.rows)[0] || []).length, w = arr(t.w).length ? arr(t.w) : Array(n).fill(1), tot = w.reduce(function (a, x) { return a + x; }, 0), cw = w.map(function (x) { return Math.round(FULL * x / tot); });
        function cell(text, hd, i) { return new D.TableCell({ width: { size: cw[i], type: D.WidthType.DXA }, shading: hd ? { fill: DARK, type: D.ShadingType.CLEAR, color: 'auto' } : undefined, margins: { top: 70, bottom: 70, left: 110, right: 110 }, borders: { top: none, left: none, right: none, bottom: hd ? none : thin }, children: [new D.Paragraph({ children: rs(text, hd ? { bold: true, color: 'FFFFFF', size: 19 } : { size: 19 }), spacing: { after: 0, line: 252 } })] }); }
        var rows = []; if (cols.length) rows.push(new D.TableRow({ tableHeader: true, cantSplit: true, children: cols.map(function (c, i) { return cell(c, true, i); }) }));
        arr(t.rows).forEach(function (r) { rows.push(new D.TableRow({ cantSplit: true, children: arr(r).map(function (c, i) { return cell(c, false, i); }) })); });
        kids.push(new D.Table({ width: { size: FULL, type: D.WidthType.DXA }, columnWidths: cw, rows: rows })); kids.push(P('', { after: 80 }));
      }
      function cardsTbl(cs, ratios) {
        cs = arr(cs); var n = cs.length, w = Array.isArray(ratios) ? ratios : Array(n).fill(1), tot = w.reduce(function (a, x) { return a + x; }, 0), gap = 160;
        var cw = w.map(function (x) { return Math.round((FULL - gap * (n - 1)) * x / tot); });
        var cells = []; cs.forEach(function (c, i) {
          if (typeof c === 'string') c = { p: c };
          var dk = /dark|navy|green/.test(c.s || ''), fill = dk ? DARK : (c.s === 'white' ? 'FFFFFF' : SOFT), ink = dk ? 'FFFFFF' : INK, ch = [];
          if (c.tag) ch.push(new D.Paragraph({ children: [new D.TextRun({ text: String(c.tag).toUpperCase(), bold: true, size: 15, color: dk ? ACC : MUTED, font: BF })], spacing: { after: 60 } }));
          if (c.big || c.v) ch.push(new D.Paragraph({ children: [new D.TextRun({ text: String(c.big || c.v), bold: true, size: 44, color: dk ? 'FFFFFF' : HEAD, font: HF })], spacing: { after: 40 } }));
          if (c.h) ch.push(new D.Paragraph({ children: rs(c.h, { bold: true, color: dk ? 'FFFFFF' : HEAD, size: 23, font: HF }), spacing: { after: 60 } }));
          arr(c.p || c.l).forEach(function (p) { ch.push(new D.Paragraph({ children: rs(p, { color: ink, size: 19 }), spacing: { after: 60, line: 264 } })); });
          arr(c.b).forEach(function (p) { ch.push(new D.Paragraph({ children: [new D.TextRun({ text: '•  ', color: ink, size: 19, font: BF })].concat(rs(p, { color: ink, size: 19 })), indent: { left: 200, hanging: 200 }, spacing: { after: 40, line: 264 } })); });
          if (c.src || c.s2) ch.push(new D.Paragraph({ children: rs(c.src, { color: dk ? 'C9D3E0' : MUTED, size: 15 }), spacing: { after: 0 } }));
          if (!ch.length) ch.push(new D.Paragraph(''));
          cells.push(new D.TableCell({ width: { size: cw[i], type: D.WidthType.DXA }, shading: { fill: fill, type: D.ShadingType.CLEAR, color: 'auto' }, margins: { top: 140, bottom: 140, left: 160, right: 160 }, borders: { top: none, bottom: none, left: none, right: none }, children: ch }));
          if (i < n - 1) cells.push(new D.TableCell({ width: { size: gap, type: D.WidthType.DXA }, borders: { top: none, bottom: none, left: none, right: none }, children: [new D.Paragraph('')] }));
        });
        var cwAll = []; cw.forEach(function (x, i) { cwAll.push(x); if (i < n - 1) cwAll.push(gap); });
        kids.push(new D.Table({ width: { size: FULL, type: D.WidthType.DXA }, columnWidths: cwAll, borders: noB, rows: [new D.TableRow({ cantSplit: true, children: cells })] })); kids.push(P('', { after: 80 }));
      }
      if (cfg.k) kids.push(P(String(cfg.k).toUpperCase(), { run: { bold: true, color: MUTED, size: 17 }, after: 120, line: 240 }));
      kids.push(new D.Paragraph({ heading: D.HeadingLevel.TITLE, children: rs(cfg.title || 'Document', { bold: true, color: HEAD, size: 48, font: HF }), spacing: { before: 0, after: 120, line: 240 } }));
      if (cfg.sub) kids.push(P(cfg.sub, { run: { color: INK, size: 25 }, after: 80 }));
      kids.push(P([cfg.date, cfg.draft === false ? '' : 'Draft from source-bound records. Not reviewed. Not approved.'].filter(Boolean).join(' · '), { run: { color: MUTED, size: 18 }, after: 280 }));
      arr(cfg.blocks).forEach(function (b) {
        if (b.h) kids.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, keepNext: true, children: rs(b.h, { bold: true, color: HEAD, size: 30, font: HF }), spacing: { before: 320, after: 120 }, border: { bottom: thin } }));
        else if (b.h2) kids.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_2, keepNext: true, children: rs(b.h2, { bold: true, color: HEAD, size: 25, font: HF }), spacing: { before: 220, after: 80 } }));
        else if (b.p) arr(b.p).forEach(function (x) { kids.push(P(x)); });
        else if (b.ul || b.b) bulletsP(b.ul || b.b);
        else if (b.ol) { var ref = 'mm-num-' + numRefs.length; numRefs.push(ref); bulletsP(b.ol, ref); }
        else if (b.table) tbl(b.table);
        else if (b.cards || b.stats) cardsTbl((b.cards || b.stats).map(function (x) { return typeof x === 'string' ? x : Object.assign({}, x, { big: x.big || x.v, p: x.p || x.l }); }), b.cols);
        else if (b.note) {
          var n = typeof b.note === 'object' && !Array.isArray(b.note) ? b.note : { b: b.note }, sh = { fill: SOFT, type: D.ShadingType.CLEAR, color: 'auto' }, bl = { left: { style: D.BorderStyle.SINGLE, size: 24, color: ACC, space: 8 } };
          var lines = (n.h ? [{ t: n.h, bold: true }] : []).concat(Array.isArray(n.b) ? n.b.map(function (x) { return { t: '•  ' + x }; }) : (n.b ? [{ t: n.b }] : []));
          lines.forEach(function (l, i) { kids.push(new D.Paragraph({ children: rs(l.t, { bold: l.bold, color: INK }), shading: sh, border: bl, indent: { left: 180, right: 180 }, spacing: { before: i ? 0 : 120, after: i === lines.length - 1 ? 200 : 40 } })); });
        }
        else if (b.quote) { kids.push(P(b.quote, { run: { bold: true, color: HEAD, size: 28, font: HF }, before: 200, after: 60, line: 264 })); if (b.who) kids.push(P(b.who, { run: { color: MUTED, size: 19 }, after: 200 })); }
        else if (b.src) kids.push(P('Source: ' + b.src, { run: { color: MUTED, size: 16 }, after: 160 }));
        else if (b.pb) kids.push(new D.Paragraph({ children: [new D.PageBreak()] }));
      });
      function b64(dataUrl) { var s = atob(dataUrl.split(',')[1]), u = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; }
      function imgRun(url, h) { if (!url) return Promise.resolve(new D.TextRun('')); return new Promise(function (res) { var im = new Image(); im.onload = function () { res(new D.ImageRun({ data: b64(url), transformation: { width: Math.round(im.naturalWidth * h / im.naturalHeight), height: h } })); }; im.src = url; }); }
      return Promise.all([imgRun(T.img.docL, Math.round(T.docH[0] * 0.8)), imgRun(T.img.docR, Math.round(T.docH[1] * 0.8))]).then(function (lg) {
        var header = new D.Header({ children: [new D.Paragraph({ tabStops: [{ type: D.TabStopType.RIGHT, position: FULL }], border: { bottom: { style: D.BorderStyle.SINGLE, size: 12, color: ACC, space: 6 } }, children: [lg[0], new D.TextRun({ text: '\t' }), lg[1]] })] });
        var footer = new D.Footer({ children: [new D.Paragraph({ tabStops: [{ type: D.TabStopType.RIGHT, position: FULL }], children: [new D.TextRun({ text: cfg.draft === false ? (T.name + (T.agency ? ' · ' + T.agency : '')) : 'Draft - not reviewed - not approved', font: BF, size: 15, color: MUTED }), new D.TextRun({ text: '\t' }), new D.TextRun({ children: ['Page ', D.PageNumber.CURRENT, ' of ', D.PageNumber.TOTAL_PAGES], font: BF, size: 15, color: MUTED })] })] });
        var numbering = [{ reference: 'mm-bul', levels: [{ level: 0, format: D.LevelFormat.BULLET, text: '•', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] }];
        numRefs.forEach(function (r) { numbering.push({ reference: r, levels: [{ level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 300 } } } }] }); });
        var doc = new D.Document({
          creator: cfg.author || 'Health Companions', title: cfg.title || 'Document',
          styles: { default: { document: { run: { font: BF, size: 21, color: INK } } }, paragraphStyles: [{ id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: HF, bold: true, size: 30, color: HEAD } }, { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: HF, bold: true, size: 25, color: HEAD } }, { id: 'Title', name: 'Title', basedOn: 'Normal', next: 'Normal', run: { font: HF, bold: true, size: 48, color: HEAD } }] },
          numbering: { config: numbering },
          sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134, header: 567, footer: 567 } } }, headers: { default: header }, footers: { default: footer }, children: kids }]
        });
        return D.Packer.toBlob(doc);
      });
    });
  }

  /* ------------------------------------------------------------------ document (A4) renderer + paginator */
  function docCss() {
    return ".pg.a4{width:794px;height:1123px;padding:0;display:block;position:relative;background:#fff;color:var(--ink)}" +
      ".a4 .hd{position:absolute;left:64px;right:64px;top:34px;height:44px;display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid var(--accent)}" +
      ".a4 .hd img{display:block;width:auto}" +
      ".a4 .bd{position:absolute;left:64px;right:64px;top:100px;bottom:70px;overflow:hidden;font-size:13.5px;line-height:1.5}" +
      ".a4 .fd{position:absolute;left:64px;right:64px;bottom:30px;display:flex;justify-content:space-between;font-size:10px;color:var(--muted)}" +
      ".a4 .k{font-size:10.5px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:var(--muted);margin:0 0 6px;opacity:1}" +
      ".a4 h1{font-family:var(--fh);font-size:30px;line-height:1.12;margin:0 0 8px;color:var(--head)}" +
      ".a4 .sub{font-size:16px;line-height:1.35;margin:0 0 6px}.a4 .meta{font-size:11px;color:var(--muted);margin:0 0 18px}" +
      ".a4 h2{font-size:19px;line-height:1.25;margin:20px 0 8px;padding-bottom:4px;border-bottom:1px solid var(--rule)}" +
      ".a4 h3{font-size:15px;line-height:1.3;margin:14px 0 6px}" +
      ".a4 p{margin:0 0 9px}.a4 ul.bl{margin:0 0 9px}.a4 ul.nl li{padding-left:1.6em}.a4 ul.nl .nm{position:absolute;left:0;top:0}" +
      ".a4 table{font-size:12px;margin:4px 0 12px}" +
      ".a4 .note{background:var(--cardSoft);border-left:4px solid var(--accent);padding:9px 13px;margin:6px 0 12px}.a4 .note .t{font-weight:700;margin-bottom:3px}" +
      ".a4 .note p:last-child,.a4 .note ul:last-child{margin-bottom:0}" +
      ".a4 .qt{font-size:18px;line-height:1.3;margin:10px 0 4px}.a4 .who{font-size:12px;color:var(--muted);margin:0 0 12px}" +
      ".a4 .srcl{font-size:10.5px;color:var(--muted);margin:-3px 0 12px}" +
      ".a4 .grid{display:grid;gap:10px;margin:4px 0 12px}.a4 .c{font-size:12.5px;line-height:1.45;padding:12px 14px;background:var(--cardSoft)}.a4 .c.white{background:#fff;border:1px solid var(--rule)}" +
      ".a4 .c .big{font-size:30px}";
  }
  function docBlocks(cfg) {
    var out = [];
    out.push('<div data-keep="1">' + (cfg.k ? '<div class="k">' + md(cfg.k) + '</div>' : '') + '<h1>' + md(cfg.title || 'Document') + '</h1>' + (cfg.sub ? '<div class="sub">' + md(cfg.sub) + '</div>' : '') +
      '<div class="meta">' + md([cfg.date, cfg.draft === false ? '' : 'Draft from source-bound records. Not reviewed. Not approved.'].filter(Boolean).join(' · ')) + '</div></div>');
    arr(cfg.blocks).forEach(function (b) {
      if (b.h) out.push('<h2 data-next="1">' + md(b.h) + '</h2>');
      else if (b.h2) out.push('<h3 data-next="1">' + md(b.h2) + '</h3>');
      else if (b.p) arr(b.p).forEach(function (x) { out.push('<p>' + md(x) + '</p>'); });
      else if (b.ul || b.b) out.push(bullets(b.ul || b.b));
      else if (b.ol) out.push('<ul class="bl nl">' + arr(b.ol).map(function (x, i) { return '<li><b class="nm">' + (i + 1) + '.</b><span>' + md(x) + '</span></li>'; }).join('') + '</ul>');
      else if (b.table) out.push(table(b.table));
      else if (b.cards || b.stats) { var cs = arr(b.cards || b.stats).map(function (x) { return typeof x === 'string' ? x : Object.assign({}, x, { big: x.big || x.v, p: x.p || x.l }); }); out.push('<div class="grid" style="grid-template-columns:' + cols(b.cols, cs.length) + '">' + cs.map(card).join('') + '</div>'); }
      else if (b.note) { var n = typeof b.note === 'object' && !Array.isArray(b.note) ? b.note : { b: b.note }; out.push('<div class="note">' + (n.h ? '<div class="t">' + md(n.h) + '</div>' : '') + (Array.isArray(n.b) ? bullets(n.b) : '<p>' + md(n.b) + '</p>') + '</div>'); }
      else if (b.quote) out.push('<div data-keep="1"><div class="qt">' + md(b.quote) + '</div>' + (b.who ? '<div class="who">' + md(b.who) + '</div>' : '') + '</div>');
      else if (b.src) out.push('<div class="srcl">Source: ' + md(b.src) + '</div>');
      else if (b.pb) out.push('<hr data-pb="1">');
    });
    return out;
  }
  function paginate(host, cfg, T) {
    var blocks = docBlocks(cfg), pages = [], cur, bd;
    function newPage() {
      var pg = document.createElement('section'); pg.className = 'pg a4';
      pg.innerHTML = '<div class="hd">' + (T.img.docL ? '<img src="' + T.img.docL + '" style="height:' + T.docH[0] + 'px">' : '<span></span>') + (T.img.docR ? '<img src="' + T.img.docR + '" style="height:' + T.docH[1] + 'px">' : '<span></span>') + '</div><div class="bd"></div><div class="fd"><span>' + esc(cfg.draft === false ? T.name + (T.agency ? ' · ' + T.agency : '') : DRAFT) + '</span><span class="pn"></span></div>';
      var slot = document.createElement('div'); slot.className = 'slot'; slot.appendChild(pg); host.appendChild(slot);
      pages.push(pg); cur = pg; bd = pg.querySelector('.bd');
    }
    function fits() { return bd.scrollHeight <= bd.clientHeight + 1; }
    newPage();
    var tmp = document.createElement('div');
    blocks.forEach(function (html) {
      tmp.innerHTML = html; var el = tmp.firstElementChild; if (!el) return;
      if (el.tagName === 'HR') { if (bd.children.length) newPage(); return; }
      bd.appendChild(el);
      if (fits()) return;
      bd.removeChild(el);
      var splittable = el.tagName === 'TABLE' || el.tagName === 'UL' || el.tagName === 'OL';
      if (splittable) {
        var isT = el.tagName === 'TABLE', hdr = isT && el.rows[0] && el.rows[0].cells[0].tagName === 'TH' ? el.rows[0] : null;
        var items = isT ? Array.prototype.slice.call(el.rows, hdr ? 1 : 0) : Array.prototype.slice.call(el.children);
        while (items.length) {
          var part = el.cloneNode(false); if (isT && el.querySelector('colgroup')) part.appendChild(el.querySelector('colgroup').cloneNode(true));
          if (hdr) part.appendChild(hdr.cloneNode(true)); bd.appendChild(part); var added = 0;
          while (items.length) { part.appendChild(items[0]); if (!fits()) { part.removeChild(items[0]); break; } items.shift(); added++; }
          if (!added) { bd.removeChild(part); if (!bd.children.length) { part.appendChild(items.shift()); bd.appendChild(part); } newPage(); continue; }
          if (items.length) newPage();
        }
        return;
      }
      /* keep headings with the next block */
      var last = bd.lastElementChild; newPage();
      if (last && last.getAttribute('data-next')) { last.parentNode.removeChild(last); bd.appendChild(last); }
      bd.appendChild(el);
    });
    pages.forEach(function (p, i) { p.querySelector('.pn').textContent = 'Page ' + (i + 1) + ' of ' + pages.length; });
    return pages;
  }

  /* ------------------------------------------------------------------ viewer
     App chrome stays neutral (light or dark with the system); the brand lives inside the slides and pages.
     Deck: PowerPoint-style scrollable slide rail, one slide on stage, Previous / Next, arrow keys, Sorter, Outline, Present.
     Document: page rail plus scrolling pages. Page: Desktop / Tablet / Mobile width preview.
     Where the host frame cannot download, the Download panel shows the HTML route instead of failing silently. */
  function uiCss() {
    var F = 'font:700 12px/1.2 Arial,Helvetica,sans-serif;';
    return ".hc{--bg:#e9ecf0;--bar:#fff;--line:#d7dce3;--tx:#1b1f27;--mu:#5f6673;--hi:#2557d6;--btn:#fff;--btnh:#f1f3f6;--rail:#f6f7f9;--on:#e3ebfc;" +
      "position:relative;font:13px/1.4 Arial,Helvetica,sans-serif;color:var(--tx);background:var(--bg);height:100vh;min-height:420px;display:flex;flex-direction:column;overflow:hidden}" +
      "@media (prefers-color-scheme:dark){.hc{--bg:#16181c;--bar:#22252b;--line:#363a43;--tx:#eceef2;--mu:#a2a8b4;--hi:#86a8ff;--btn:#2a2e35;--btnh:#333843;--rail:#1d2025;--on:#2a3550}}" +
      ".hc button{font-family:Arial,Helvetica,sans-serif}.hc [hidden]{display:none!important}" +
      ".hcbar{flex:0 0 auto;display:flex;align-items:center;gap:8px;padding:8px 12px;background:var(--bar);border-bottom:1px solid var(--line);flex-wrap:wrap}" +
      ".hcbar .tt{flex:1 1 160px;min-width:0}.hcbar .tt b{display:block;font-size:13px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.hcbar .tt span{display:block;font-size:11px;color:var(--mu);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}" +
      ".hcbar label{font-size:11px;color:var(--mu);display:flex;align-items:center;gap:6px}" +
      ".hcsel{background:var(--btn);color:var(--tx);border:1px solid var(--line);border-radius:6px;padding:6px 8px;font:12px Arial,Helvetica,sans-serif;max-width:190px}" +
      ".hcseg{display:flex;border:1px solid var(--line);border-radius:6px;overflow:hidden;background:var(--btn)}.hcseg button{background:transparent;color:var(--mu);border:0;border-left:1px solid var(--line);padding:6px 10px;" + F + "cursor:pointer}.hcseg button:first-child{border-left:0}.hcseg button.on{background:var(--on);color:var(--tx)}" +
      ".hcbtn{background:var(--btn);color:var(--tx);border:1px solid var(--line);border-radius:6px;padding:6px 10px;" + F + "cursor:pointer}.hcbtn:hover{background:var(--btnh)}.hcbtn:disabled{opacity:.4;cursor:default}" +
      ".hcdl{background:var(--tx);color:var(--bar);border:0;border-radius:6px;padding:7px 14px;" + F + "cursor:pointer}.hcdl:hover{opacity:.88}" +
      ".hcinfo{flex:0 0 auto;display:flex;gap:8px;align-items:center;padding:7px 12px;background:var(--on);border-bottom:1px solid var(--line);font-size:12.5px}.hcinfo a{color:var(--hi);cursor:pointer;text-decoration:underline;margin-left:auto;white-space:nowrap}" +
      ".mmwarn{flex:0 0 auto;background:#fff3cd;color:#5c4400;padding:7px 12px;font:12px Arial,sans-serif;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;cursor:pointer}.mmwarn.open{white-space:normal}" +
      ".hcbody{flex:1 1 auto;min-height:0;display:flex}" +
      ".hcrail{flex:0 0 176px;overflow-y:auto;background:var(--rail);border-right:1px solid var(--line);padding:12px 10px 12px 6px;display:flex;flex-direction:column;gap:12px;scrollbar-width:thin}" +
      ".hcth{display:flex;gap:6px;align-items:flex-start;background:none;border:0;padding:0;margin:0;cursor:pointer;color:var(--mu);text-align:left;width:100%;flex:0 0 auto}" +
      ".hcth .n{flex:0 0 20px;font:700 11px Arial,sans-serif;text-align:right;padding-top:2px}" +
      ".hcth .tb{flex:1 1 auto;min-width:0;display:block;position:relative;overflow:hidden;background:#fff;outline:1px solid var(--line);border-radius:3px}" +
      ".hcth:hover .tb{outline:2px solid var(--mu)}.hcth.on .tb{outline:3px solid var(--hi)}.hcth.on .n{color:var(--hi)}" +
      ".tb>.pg{position:absolute;left:0;top:0;transform-origin:0 0;pointer-events:none}" +
      ".hcstage{flex:1 1 auto;min-width:0;min-height:0;position:relative;display:flex;flex-direction:column}" +
      ".mmwrap{flex:1 1 auto;min-height:0;position:relative}" +
      ".slot{position:relative;overflow:hidden;box-shadow:0 2px 14px rgba(0,0,0,.18);background:#fff;flex:0 0 auto}.slot>.pg{position:absolute;left:0;top:0;transform-origin:0 0}" +
      ".mmwrap.one .slot{position:absolute;opacity:0;pointer-events:none}.mmwrap.one .slot.on{opacity:1;pointer-events:auto;z-index:1}" +
      ".mmwrap.scroll{overflow-y:auto;padding:20px 16px;display:flex;flex-direction:column;align-items:center;gap:18px}" +
      ".hcnav{flex:0 0 auto;display:flex;align-items:center;justify-content:center;gap:10px;padding:6px 12px 12px}.hcnav .ct{min-width:74px;text-align:center;" + F + "color:var(--tx)}" +
      ".hcsort,.hcout{position:absolute;inset:0;z-index:3;overflow-y:auto;background:var(--bg)}" +
      ".hcsort{padding:18px;display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:20px 16px;align-content:start}" +
      ".hcsort .hcth{flex-direction:column;gap:6px}.hcsort .hcth .tb{width:100%}.hcsort .hcth .n{flex:none;width:100%;text-align:left;padding:0;font-size:12px;color:var(--tx);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.hcsort .hcth .n i{font-style:normal;color:var(--mu);margin-right:6px}" +
      ".hcout{padding:18px 20px}.hcout ol{max-width:860px;margin:0 auto;padding:0;list-style:none}" +
      ".hcout ol>li{display:flex;gap:12px;padding:12px 14px;margin:0 0 8px;background:var(--bar);border:1px solid var(--line);border-radius:8px;cursor:pointer}.hcout ol>li:hover{border-color:var(--hi)}.hcout ul li{margin:0 0 2px}" +
      ".hcout .n{flex:0 0 24px;font:700 13px Arial,sans-serif;color:var(--mu)}.hcout .bd{min-width:0}.hcout b{display:block;font-size:14px;margin-bottom:4px}.hcout ul{margin:0;padding-left:18px;color:var(--mu);font-size:12.5px}" +
      ".hcpanel{position:absolute;right:12px;top:52px;z-index:50;width:min(380px,calc(100vw - 24px));background:#fff;color:#1b1f2a;border-radius:10px;box-shadow:0 12px 40px rgba(0,0,0,.28);padding:16px 18px}" +
      ".hcpanel h4{margin:0 0 4px;font-size:15px}.hcpanel p{margin:0 0 10px;color:#4b5263;font-size:12.5px}.hcpanel ol{list-style:none;margin:0;padding:0;counter-reset:s}" +
      ".hcpanel li{counter-increment:s;position:relative;padding:0 0 12px 34px;font-size:13px}.hcpanel li:before{content:counter(s);position:absolute;left:0;top:-1px;width:22px;height:22px;border-radius:50%;background:#17191e;color:#fff;font:700 12px/22px Arial,sans-serif;text-align:center}" +
      ".hcpanel .opt{display:flex;flex-direction:column;align-items:flex-start;width:100%;text-align:left;background:#f4f5f8;border:1px solid #e1e4ea;border-radius:8px;padding:10px 12px;margin:0 0 8px;cursor:pointer;font:700 13px Arial,sans-serif;color:#1b1f2a}" +
      ".hcpanel .opt span{font-weight:400;font-size:12px;color:#5b6273;margin-top:2px}.hcpanel .opt:hover{border-color:#9aa3b5;background:#eef0f5}.hcpanel .opt:disabled{opacity:.6;cursor:wait}" +
      ".hcpanel .ic{display:inline-block;border:1px solid #9aa3b5;border-radius:4px;padding:0 5px;font-weight:700;background:#f4f5f8}.hcpanel .x{position:absolute;right:10px;top:8px;border:0;background:none;font-size:18px;cursor:pointer;color:#6b7280}" +
      ".hcpanel.flash{animation:hcfl 1s ease 2}@keyframes hcfl{50%{box-shadow:0 0 0 4px rgba(37,87,214,.35),0 12px 40px rgba(0,0,0,.28)}}" +
      ".hcpv{margin:0 auto;width:100%;background:#fff;transition:max-width .2s}.hcpv.dev{box-shadow:0 2px 14px rgba(0,0,0,.18);border-radius:6px;overflow:hidden}" +
      ".hc.present{background:#000}.hc.present .hcbar,.hc.present .hcinfo,.hc.present .mmwarn,.hc.present .hcrail,.hc.present .hcnav{display:none}.hc.present .slot{box-shadow:none;cursor:pointer}" +
      ".hcexit{position:absolute;right:12px;bottom:10px;z-index:5;font:12px Arial,sans-serif;color:#cfd3da;background:rgba(0,0,0,.6);padding:4px 10px;border-radius:12px;border:0;cursor:pointer}" +
      ".pg a{color:inherit;text-decoration:underline;text-underline-offset:2px}" +
      "@media (max-width:760px){.hcbody{flex-direction:column}.hcrail{order:2;flex:0 0 auto;flex-direction:row;overflow-x:auto;overflow-y:hidden;border-right:0;border-top:1px solid var(--line);padding:8px}" +
      ".hcrail .hcth{width:auto}.hcrail .hcth .tb{flex:0 0 112px;width:112px}.hcrail.a4 .hcth .tb{flex-basis:64px;width:64px}.hcbar label span{display:none}}" +
      "@media print{.hc{height:auto;overflow:visible;background:#fff}.hcbar,.hcinfo,.hcpanel,.hcnav,.hcrail,.hcsort,.hcout,.mmwarn{display:none!important}.mmwrap.scroll{overflow:visible}}";
  }
  /* thumbnails: clones of the real pages, scaled to whatever width CSS gives them */
  function thumbs(box, pages, ratio, label) {
    box.innerHTML = pages.map(function (pg, i) {
      return '<button type="button" class="hcth" data-i="' + i + '" title="' + esc(label ? label(i) : String(i + 1)) + '"><span class="n">' + (label ? '<i>' + (i + 1) + '</i>' + esc(label(i)) : (i + 1)) + '</span><span class="tb" style="aspect-ratio:' + ratio + '"></span></button>';
    }).join('');
    var btns = Array.prototype.slice.call(box.children);
    btns.forEach(function (b, i) { var c = pages[i].cloneNode(true); c.style.transform = ''; c.removeAttribute('id'); b.querySelector('.tb').appendChild(c); });
    return btns;
  }
  function scaleThumbs(box) {
    if (!box || box.hidden) return;
    box.querySelectorAll('.tb').forEach(function (tb) { var pg = tb.firstElementChild; if (pg && tb.clientWidth) pg.style.transform = 'scale(' + (tb.clientWidth / pg.offsetWidth) + ')'; });
  }
  /* one page centred in the stage (deck) */
  function fitStage(wrap, slots, pad) {
    var W = wrap.clientWidth - pad * 2, H = wrap.clientHeight - pad * 2; if (W <= 0 || H <= 0) return;
    slots.forEach(function (s) {
      var pg = s.firstElementChild, k = Math.min(W / pg.offsetWidth, H / pg.offsetHeight), w = pg.offsetWidth * k, h = pg.offsetHeight * k;
      s.style.width = w + 'px'; s.style.height = h + 'px'; s.style.left = (wrap.clientWidth - w) / 2 + 'px'; s.style.top = (wrap.clientHeight - h) / 2 + 'px';
      pg.style.transform = 'scale(' + k + ')';
    });
  }
  /* a column of pages (document) */
  function fitColumn(wrap, maxW) {
    var w = Math.min(maxW, wrap.clientWidth - 32); if (w <= 0) return;
    Array.prototype.forEach.call(wrap.children, function (s) { var pg = s.firstElementChild; if (!pg) return; var k = w / pg.offsetWidth; s.style.width = w + 'px'; s.style.height = pg.offsetHeight * k + 'px'; pg.style.transform = 'scale(' + k + ')'; });
  }
  function brandsOf(cfg, T) {
    if (cfg._brands) return cfg._brands;
    var sib = arr(T.siblings), name = function (id) { for (var i = 0; i < sib.length; i++) if (sib[i].id === id) return sib[i].label; return id === T.id ? (T.label || T.name) : id; };
    var list = cfg.themes ? arr(cfg.themes).map(function (t) { t = ALIAS[t] || t; return { id: t, label: name(t) }; }) : sib.length ? sib.slice() : [{ id: T.id, label: T.label || T.name }];
    if (!list.some(function (b) { return b.id === T.id; })) list.unshift({ id: T.id, label: T.label || T.name });
    return (cfg._brands = list);
  }
  var APP = null; /* current mount: { root, style, cfg, kind, go, closePanel, exitPresent } */
  function unmount() { if (!APP) return; if (APP.ro) APP.ro.disconnect(); if (APP.root && APP.root.parentNode) APP.root.parentNode.removeChild(APP.root); if (APP.style && APP.style.parentNode) APP.style.parentNode.removeChild(APP.style); APP = null; }
  document.addEventListener('keydown', function (e) {
    if (!APP || /^(INPUT|SELECT|TEXTAREA)$/.test((e.target && e.target.tagName) || '')) return;
    var k = e.key;
    if (k === 'Escape') { if (APP.exitPresent && APP.exitPresent()) return; if (APP.closePanel) APP.closePanel(); return; }
    if (!APP.go) return;
    if (k === 'ArrowRight' || k === 'ArrowDown' || k === 'PageDown' || (k === ' ' && APP.presenting)) { APP.go(1); e.preventDefault(); }
    else if (k === 'ArrowLeft' || k === 'ArrowUp' || k === 'PageUp') { APP.go(-1); e.preventDefault(); }
    else if (k === 'Home') { APP.go(-1e6); e.preventDefault(); } else if (k === 'End') { APP.go(1e6); e.preventDefault(); }
  });
  document.addEventListener('fullscreenchange', function () { if (APP && APP.presenting && !document.fullscreenElement && APP.exitPresent) APP.exitPresent(); });
  window.addEventListener('resize', function () { if (APP && APP.layout) APP.layout(); });
  function shell(cfg, T, kind) {
    unmount();
    var st = document.createElement('style'); st.textContent = css(T) + uiCss() + (kind === 'doc' ? docCss() : '') + (kind === 'page' ? pageCss() : ''); document.head.appendChild(st);
    var root = document.createElement('div'); root.className = 'hc'; document.body.appendChild(root);
    var brands = brandsOf(cfg, T), noun = kind === 'doc' ? 'document' : kind === 'page' ? 'page' : 'deck';
    var bar = document.createElement('div'); bar.className = 'hcbar';
    bar.innerHTML = '<div class="tt"><b>' + esc(cfg.title || 'Untitled ' + noun) + '</b><span class="st">Loading...</span></div>' +
      (brands.length > 1 ? '<label><span>Brand</span><select class="hcsel" data-brand aria-label="Brand">' + brands.map(function (b) { return '<option value="' + esc(b.id) + '"' + (b.id === T.id ? ' selected' : '') + '>' + esc(b.label) + '</option>'; }).join('') + '</select></label>' : '') +
      (kind === 'deck' ? '<div class="hcseg" role="tablist" aria-label="View"><button type="button" data-v="slides" class="on">Slides</button><button type="button" data-v="sorter">Sorter</button><button type="button" data-v="outline">Outline</button></div><button type="button" class="hcbtn" data-present>&#9655; Present</button>' : '') +
      (kind === 'page' ? '<div class="hcseg" aria-label="Width"><button type="button" data-w="d" class="on">Desktop</button><button type="button" data-w="t">Tablet</button><button type="button" data-w="m">Mobile</button></div>' : '') +
      '<button type="button" class="hcdl" data-dl>&#8595; Download</button>';
    root.appendChild(bar);
    var info = null;
    if (FRAMED) {
      info = document.createElement('div'); info.className = 'hcinfo';
      info.innerHTML = '<span><b>To download:</b> click the <b>download icon &#8615;</b> at the top right of this panel, choose <b>HTML</b>, open the file, then click <b>Download</b> there.</span><a data-how>Show me</a>';
      root.appendChild(info);
    }
    var warn = document.createElement('div'); warn.className = 'mmwarn'; warn.hidden = true; warn.title = 'Click to show all'; warn.addEventListener('click', function () { warn.classList.toggle('open'); if (APP && APP.layout) APP.layout(); }); root.appendChild(warn);
    var body = document.createElement('div'); body.className = 'hcbody'; root.appendChild(body);
    var rail = null; if (kind !== 'page') { rail = document.createElement('nav'); rail.className = 'hcrail' + (kind === 'doc' ? ' a4' : ''); rail.setAttribute('aria-label', kind === 'doc' ? 'Pages' : 'Slides'); body.appendChild(rail); }
    var stage = document.createElement('div'); stage.className = 'hcstage'; body.appendChild(stage);
    var host = document.createElement('div'); host.className = 'mmwrap'; stage.appendChild(host);
    var panel = document.createElement('div'); panel.className = 'hcpanel'; panel.hidden = true; root.appendChild(panel);
    APP = { root: root, style: st, cfg: cfg, kind: kind };
    var ui = { root: root, bar: bar, info: info, warn: warn, body: body, rail: rail, stage: stage, host: host, panel: panel, st: bar.querySelector('.st'), kind: kind, state: {} };
    var sel = bar.querySelector('[data-brand]');
    if (sel) sel.addEventListener('change', function () {
      var c = Object.assign({}, cfg, { theme: sel.value, _brands: brands, _at: ui.state.at, _view: ui.state.view, _width: ui.state.width });
      ui.st.textContent = 'Switching brand...'; (kind === 'doc' ? window.mmDoc : kind === 'page' ? window.mmPage : window.mmDeck)(c);
    });
    return ui;
  }
  function openPanel(ui, cfg, T, getPages, flash) {
    var p = ui.panel, kind = ui.kind, f1 = kind === 'doc' ? 'Word' : 'PowerPoint';
    if (FRAMED) {
      p.innerHTML = '<button class="x" type="button" aria-label="Close">&times;</button><h4>Download this ' + (kind === 'page' ? 'page' : kind) + '</h4>' +
        '<p>This workspace does not allow downloads from inside the preview, so it takes three quick steps:</p><ol>' +
        '<li>Click the <span class="ic">&#8615;</span> download icon at the <b>top right of this panel</b> and choose <b>HTML</b>.</li>' +
        '<li>Open the downloaded file (click it in your browser downloads bar, or double-click it in Downloads).</li>' +
        (kind === 'page' ? '<li>That file is the page. To get a PDF, click <b>Download</b> there and choose <b>PDF</b>.</li>' : '<li>Click <b>Download</b> on that page and choose <b>' + f1 + '</b> or <b>PDF</b>. It saves straight away.</li>') + '</ol>';
    } else {
      var opts = kind === 'page' ? [['print', 'PDF', 'Opens the print dialog: choose Save as PDF']] :
        [[kind === 'doc' ? 'docx' : 'pptx', f1 + (kind === 'doc' ? ' (.docx)' : ' (.pptx)'), 'Editable, on brand, native text'], ['pdf', 'PDF', 'For sharing and printing, fonts embedded']];
      p.innerHTML = '<button class="x" type="button" aria-label="Close">&times;</button><h4>Download</h4><p>Choose a format. Files save to your Downloads folder.</p>' +
        opts.map(function (o) { return '<button type="button" class="opt" data-a="' + o[0] + '">' + o[1] + '<span>' + o[2] + '</span></button>'; }).join('');
      p.querySelectorAll('.opt').forEach(function (b) { b.addEventListener('click', function () { runExport(ui, cfg, T, getPages, b); }); });
    }
    p.querySelector('.x').addEventListener('click', function () { p.hidden = true; });
    p.hidden = false; if (flash) { p.classList.remove('flash'); void p.offsetWidth; p.classList.add('flash'); }
  }
  function runExport(ui, cfg, T, getPages, b) {
    var a = b.getAttribute('data-a'); if (a === 'print') { ui.panel.hidden = true; setTimeout(function () { window.print(); }, 50); return; }
    var old = b.innerHTML; b.disabled = true; b.firstChild.textContent = 'Building... ';
    var pages = getPages(), kind = ui.kind; /* every slide stays laid out (hidden ones are transparent), so exports read real geometry */
    var job = a === 'pptx' ? toPptx(pages, cfg, T) : a === 'docx' ? toDocx(cfg, T) : toPdf(pages, cfg, T, kind === 'doc' ? { w: 794, h: 1123 } : { w: 1280, h: 720 });
    job.then(function (blob) { var n = fname(cfg, a); save(blob, n); ui.st.textContent = 'Saved ' + n; ui.panel.hidden = true; })
      .catch(function (err) { ui.warn.hidden = false; ui.warn.textContent = 'Export failed: ' + (err && err.message || err); })
      .then(function () { b.disabled = false; b.innerHTML = old; });
  }
  function wire(ui, cfg, T, getPages, layout) {
    ui.bar.querySelector('[data-dl]').addEventListener('click', function () { if (!ui.panel.hidden) { ui.panel.hidden = true; return; } openPanel(ui, cfg, T, getPages, false); });
    if (ui.info) ui.info.querySelector('[data-how]').addEventListener('click', function () { openPanel(ui, cfg, T, getPages, true); });
    APP.closePanel = function () { ui.panel.hidden = true; };
    APP.layout = layout;
    if (window.ResizeObserver) { APP.ro = new ResizeObserver(function () { layout(); }); APP.ro.observe(ui.stage); }
    layout();
  }
  function b64buf(s) { var bin = atob(s), u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u.buffer; }
  var FACES = [];
  /* Never blocks rendering: any font failure falls back to Arial and the slides still draw. */
  function fontsReady(T) {
    var job;
    try {
      if (T.fontData && window.FontFace && document.fonts && document.fonts.add) {
        FACES.forEach(function (f) { try { document.fonts.delete(f); } catch (e) { } }); FACES = [];
        job = Promise.all([['MMS Body', T.files.r, '400'], ['MMS Body', T.files.b, '700'], ['MMS Head', T.files.h, '700']].map(function (f) {
          var ff = new FontFace(f[0], b64buf(T.fontData[f[1]]), { weight: f[2] }); document.fonts.add(ff); FACES.push(ff); return ff.load();
        }));
      } else if (document.fonts && document.fonts.load) {
        job = Promise.all([document.fonts.load("400 16px 'MMS Body'"), document.fonts.load("700 16px 'MMS Body'"), document.fonts.load("700 16px 'MMS Head'")]);
      } else job = Promise.resolve();
    } catch (e) { job = Promise.reject(e); }
    return Promise.race([job, new Promise(function (r) { setTimeout(r, 4000); })]).catch(function (e) { if (window.console) console.warn('HC fonts fell back to Arial:', e && e.message || e); });
  }
  function imgsReady(el) { return Promise.all(Array.prototype.slice.call(el.querySelectorAll('img')).map(function (im) { return im.complete ? 0 : new Promise(function (r) { im.onload = im.onerror = r; }); })); }

  function boot(cfg, fn) {
    loadTheme(cfg).then(function (T) { fn(T); }).catch(function (e) { var d = document.createElement('div'); d.className = 'mmwarn'; d.style.cssText = 'background:#fff3cd;color:#5c4400;padding:10px 14px;font:13px Arial,sans-serif'; d.textContent = 'Could not load theme: ' + (e && e.message || e) + '. Check the theme id (client/brand), or use "default".'; document.body.appendChild(d); });
  }
  window.mmDeck = function (cfg) { cfg = cfg || {}; boot(cfg, function (T) { deck(cfg, T); }); };
  window.mmDoc = function (cfg) { cfg = cfg || {}; boot(cfg, function (T) { docm(cfg, T); }); };
  window.mmPage = function (cfg) { cfg = cfg || {}; boot(cfg, function (T) { pagem(cfg, T); }); };

  function deck(cfg, T) {
    var ui = shell(cfg, T, 'deck'), slides = arr(cfg.slides), sn = 0;
    cfg._slides = slides;
    function build() { return slides.map(function (s, i) {
      if (s.t === 'section' && !s.n) s.n = String(++sn);
      var fn = s.html != null ? R.html : s.body ? R.page : (R[s.t] || R.grid); try { return '<div class="slot">' + fn(s, i + 1, cfg, T) + '</div>'; } catch (e) { return '<div class="slot"><section class="pg"><h2>Slide ' + (i + 1) + ' could not be drawn: ' + esc(e.message) + '</h2></section></div>'; }
    }).join(''); }
    var nav = document.createElement('div'); nav.className = 'hcnav';
    nav.innerHTML = '<button type="button" class="hcbtn" data-p>&#8249; Previous</button><span class="ct" aria-live="polite"></span><button type="button" class="hcbtn" data-n>Next &#8250;</button>';
    ui.stage.appendChild(nav);
    var exit = document.createElement('button'); exit.type = 'button'; exit.className = 'hcexit'; exit.hidden = true; exit.textContent = 'Esc to exit  ·  ← →  ·  ' ; ui.stage.appendChild(exit);
    ui.host.classList.add('one');
    Promise.all([fontsReady(T), iconsReady(cfg)]).then(function () {
      ui.host.innerHTML = build(); var pages = Array.prototype.slice.call(ui.host.querySelectorAll('section.pg')), slots = Array.prototype.slice.call(ui.host.children), w = [], cur = 0, view = 'slides', sorter = null, outline = null;
      return imgsReady(ui.host).then(function () {
        pages.forEach(function (pg, i) { fit(pg).forEach(function (m) { w.push('Slide ' + (i + 1) + ': ' + m); }); });
        var titles = pages.map(function (pg, i) { var h = pg.querySelector('h1,h2'); return (h ? (h.innerText || h.textContent).replace(/\s+/g, ' ').trim() : '') || 'Slide ' + (i + 1); });
        var rail = thumbs(ui.rail, pages, '16/9');
        rail.forEach(function (b, i) { b.addEventListener('click', function () { show(i); }); });
        function layout() { fitStage(ui.host, slots, ui.root.classList.contains('present') ? 0 : 20); scaleThumbs(ui.rail); scaleThumbs(sorter); }
        function show(i) {
          cur = Math.max(0, Math.min(pages.length - 1, i)); ui.state.at = cur;
          slots.forEach(function (s, j) { s.classList.toggle('on', j === cur); s.setAttribute('aria-hidden', j === cur ? 'false' : 'true'); });
          rail.forEach(function (t, j) { t.classList.toggle('on', j === cur); });
          nav.querySelector('.ct').textContent = (cur + 1) + ' / ' + pages.length;
          nav.querySelector('[data-p]').disabled = cur === 0; nav.querySelector('[data-n]').disabled = cur === pages.length - 1;
          exit.textContent = (cur + 1) + ' / ' + pages.length + '   ·   Esc to exit';
          var th = rail[cur]; if (th && !ui.rail.hidden) { var rr = ui.rail.getBoundingClientRect(), tr = th.getBoundingClientRect(); if (tr.top < rr.top || tr.bottom > rr.bottom || tr.left < rr.left || tr.right > rr.right) try { th.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } catch (e) { } }
        }
        function setView(v) {
          view = v; ui.state.view = v;
          ui.bar.querySelectorAll('[data-v]').forEach(function (b) { b.classList.toggle('on', b.getAttribute('data-v') === v); b.setAttribute('aria-selected', b.getAttribute('data-v') === v); });
          if (v === 'sorter' && !sorter) {
            sorter = document.createElement('div'); sorter.className = 'hcsort'; ui.stage.appendChild(sorter);
            thumbs(sorter, pages, '16/9', function (i) { return titles[i]; }).forEach(function (b, i) { b.addEventListener('click', function () { show(i); setView('slides'); }); });
          }
          if (v === 'outline' && !outline) {
            outline = document.createElement('div'); outline.className = 'hcout'; ui.stage.appendChild(outline);
            outline.innerHTML = '<ol>' + pages.map(function (pg, i) {
              var cards = pg.querySelectorAll('.main .c'), pts = Array.prototype.slice.call(cards.length ? cards : pg.querySelectorAll('.main li,.main p,.main td:first-child')).map(function (e) { return (e.innerText || e.textContent).split(/\n+/).map(function (t) { return t.trim(); }).filter(Boolean).slice(0, 2).join(' - '); }).filter(function (t, j, a) { return t && a.indexOf(t) === j; }).map(function (t) { return t.length > 200 ? t.slice(0, 197) + '...' : t; }).slice(0, 6);
              return '<li data-i="' + i + '"><span class="n">' + (i + 1) + '</span><div class="bd"><b>' + esc(titles[i]) + '</b>' + (pts.length ? '<ul>' + pts.map(function (t) { return '<li>' + esc(t) + '</li>'; }).join('') + '</ul>' : '') + '</div></li>';
            }).join('') + '</ol>';
            outline.querySelectorAll('ol>li').forEach(function (li) { li.addEventListener('click', function () { show(+li.getAttribute('data-i')); setView('slides'); }); });
          }
          if (sorter) sorter.hidden = v !== 'sorter'; if (outline) outline.hidden = v !== 'outline';
          ui.rail.hidden = v !== 'slides'; nav.hidden = v !== 'slides';
          if (v === 'sorter' && sorter.children[cur]) try { sorter.children[cur].scrollIntoView({ block: 'nearest' }); } catch (e) { }
          layout();
        }
        function present(on) {
          if (on && view !== 'slides') setView('slides');
          APP.presenting = on; ui.root.classList.toggle('present', on); exit.hidden = !on;
          if (on) { try { var r = ui.root.requestFullscreen && ui.root.requestFullscreen(); if (r && r.catch) r.catch(function () { }); } catch (e) { } }
          else if (document.fullscreenElement) { try { document.exitFullscreen(); } catch (e) { } }
          layout();
        }
        APP.exitPresent = function () { if (!APP.presenting) return false; present(false); return true; };
        nav.querySelector('[data-p]').addEventListener('click', function () { show(cur - 1); });
        nav.querySelector('[data-n]').addEventListener('click', function () { show(cur + 1); });
        exit.addEventListener('click', function () { present(false); });
        ui.host.addEventListener('click', function (e) { if (APP.presenting && !(e.target.closest && e.target.closest('a'))) show(cur + 1); });
        ui.bar.querySelectorAll('[data-v]').forEach(function (b) { b.addEventListener('click', function () { setView(b.getAttribute('data-v')); }); });
        ui.bar.querySelector('[data-present]').addEventListener('click', function () { present(true); });
        APP.go = function (d) { if (view === 'slides') show(cur + d); };
        show(cfg._at || 0); setView(/^(slides|sorter|outline)$/.test(cfg._view || '') ? cfg._view : 'slides');
        ui.st.textContent = pages.length + ' slides · ' + T.name + (FRAMED ? '' : ' · use ← → to move');
        var chk = critique(pages, slides); window.HC.lastCheck = chk;
        var msgs = (w.length ? ['Text was shrunk to fit on: ' + w.join(', ')] : []).concat(chk.warnings.length ? ['Design check: ' + chk.warnings.join('; ')] : []);
        if (msgs.length) { ui.warn.hidden = false; ui.warn.textContent = msgs.join('  |  '); }
        wire(ui, cfg, T, function () { return pages; }, layout);
      });
    }).catch(function (e) { fail(ui, e); });
  }
  function docm(cfg, T) {
    var ui = shell(cfg, T, 'doc');
    ui.host.classList.add('scroll');
    fontsReady(T).then(function () {
      var pages = paginate(ui.host, cfg, T);
      return imgsReady(ui.host).then(function () {
        var rail = thumbs(ui.rail, pages, '794/1123'), cur = -1;
        function layout() { fitColumn(ui.host, 860); scaleThumbs(ui.rail); }
        function where() { var top = ui.host.getBoundingClientRect().top + ui.host.clientHeight / 3, best = 0; pages.forEach(function (p, i) { if (p.parentNode.getBoundingClientRect().top <= top) best = i; }); return best; }
        function upd() {
          var i = where(); if (i === cur) return; cur = i; ui.state.at = i;
          ui.st.textContent = 'Page ' + (i + 1) + ' of ' + pages.length + ' · ' + T.name;
          rail.forEach(function (t, j) { t.classList.toggle('on', j === i); });
          var th = rail[i], rr = ui.rail.getBoundingClientRect(), tr = th.getBoundingClientRect(); if (tr.top < rr.top || tr.bottom > rr.bottom || tr.left < rr.left || tr.right > rr.right) try { th.scrollIntoView({ block: 'nearest', inline: 'nearest' }); } catch (e) { }
        }
        function go(i) { i = Math.max(0, Math.min(pages.length - 1, i)); ui.host.scrollTo({ top: pages[i].parentNode.offsetTop - 20, behavior: 'smooth' }); }
        rail.forEach(function (b, i) { b.addEventListener('click', function () { go(i); }); });
        ui.host.addEventListener('scroll', upd, { passive: true });
        APP.go = function (d) { go(Math.abs(d) > 1e5 ? (d > 0 ? 1e6 : 0) : where() + d); };
        wire(ui, cfg, T, function () { return pages; }, layout);
        if (cfg._at) ui.host.scrollTop = pages[Math.min(cfg._at, pages.length - 1)].parentNode.offsetTop - 20;
        upd();
      });
    }).catch(function (e) { fail(ui, e); });
  }

  /* ------------------------------------------------------------------ web page (mmPage)
     A responsive, branded page built from themed parts. Use for one-pagers, timelines, status pages, explainers.
     cfg: { theme, title, k, sub, date, sections: [{ id, k, h, lede, blocks: [...] }] }
     blocks: p, b, ol, table {cols, rows, w}, cards / stats (+cols), note {h, b}, quote + who, timeline [{d, h, p, who, s}],
             steps [{h, p}], links [{t, url, d}], src, html (themed classes only) */
  function pageCss() {
    return ".hp{container-type:inline-size;background:var(--white);color:var(--ink);font-family:var(--fb);font-size:16px;line-height:1.55}" +
      ".hp *{box-sizing:border-box}.hp a{color:var(--head);text-underline-offset:3px}" +
      ".hp .hero{background:var(--dark);color:var(--onDark);padding:44px 24px 40px}.hp .hero .in,.hp .sec .in{max-width:1040px;margin:0 auto}" +
      ".hp .hero .lg{display:flex;justify-content:space-between;align-items:center;gap:16px;margin-bottom:34px}.hp .hero .lg img{display:block;width:auto;height:22px}" +
      ".hp .hero .k{font-size:12px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:var(--kDark);margin:0 0 10px}" +
      ".hp .hero h1{font-family:var(--fh);font-weight:700;font-size:clamp(30px,4.4cqi,50px);line-height:1.06;margin:0;color:var(--headDark);max-width:900px;letter-spacing:-.01em}" +
      ".hp .hero .sub{font-size:clamp(16px,1.8cqi,19px);line-height:1.45;margin:16px 0 0;max-width:760px}.hp .hero .meta{font-size:12.5px;color:var(--kDark);margin-top:20px}" +
      ".hp .toc{position:sticky;top:0;z-index:5;background:var(--white);border-bottom:1px solid var(--rule);overflow-x:auto;white-space:nowrap}.hp .toc{padding:0 24px}.hp .toc .in{max-width:1040px;margin:0 auto;display:flex;gap:4px;position:relative;left:-10px}" +
      ".hp .toc a{display:inline-block;padding:12px 10px;font-size:13px;font-weight:700;color:var(--ink);text-decoration:none;border-bottom:3px solid transparent}.hp .toc a:hover{border-color:var(--accent)}" +
      ".hp .sec{padding:44px 24px;border-bottom:1px solid var(--rule)}.hp .sec.alt{background:var(--soft)}" +
      ".hp .sec .k{font-size:12px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:var(--muted);margin:0 0 6px}" +
      ".hp h2{font-family:var(--fh);font-weight:700;font-size:clamp(24px,2.8cqi,32px);line-height:1.15;margin:0 0 8px;color:var(--head);letter-spacing:-.01em}" +
      ".hp .lede{font-size:18px;line-height:1.5;margin:0 0 22px;max-width:780px}.hp h3{font-family:var(--fh);font-size:18px;line-height:1.3;margin:0 0 6px;color:var(--head)}" +
      ".hp p{margin:0 0 12px;max-width:780px}.hp .blk+.blk{margin-top:22px}" +
      ".hp ul.bl{list-style:none;margin:0 0 12px;padding:0;max-width:780px}.hp ul.bl li{position:relative;padding-left:1.2em;margin:0 0 .4em}.hp ul.bl li>i{position:absolute;left:.2em;top:.62em;width:.38em;height:.38em;border-radius:50%;background:var(--accent)}" +
      ".hp .grid{display:grid;gap:14px;grid-template-columns:repeat(auto-fit,minmax(220px,1fr))}" +
      ".hp .c{background:var(--card);border:1px solid var(--rule);border-radius:12px;padding:18px 20px;min-width:0}.hp .sec.alt .c{border-color:transparent}" +
      ".hp .c.dark{background:var(--cardDark);color:var(--cardDarkInk);border-color:transparent}.hp .c.dark h3,.hp .c.dark .big{color:var(--white)}.hp .c.accent{background:var(--accent);border-color:transparent}" +
      ".hp .c p{margin:0 0 6px}.hp .c p:last-child{margin:0}.hp .big{font-family:var(--fh);font-weight:700;font-size:34px;line-height:1.05;color:var(--head);margin:0 0 6px}.hp .c .s{font-size:12px;opacity:.75;margin-top:8px}" +
      ".hp .tag{display:inline-block;font-size:11px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;padding:2px 9px;border-radius:20px;background:var(--tagBg);color:var(--tagInk);margin:0 4px 8px 0}" +
      ".hp .tw{overflow-x:auto}.hp table{width:100%;border-collapse:collapse;font-size:14px;line-height:1.45;background:var(--white)}" +
      ".hp th{background:var(--dark);color:var(--white);text-align:left;padding:10px 12px;font-weight:700;vertical-align:top}.hp td{padding:9px 12px;border-bottom:1px solid var(--rule);vertical-align:top}.hp tr:nth-child(even) td{background:rgba(0,0,0,.018)}" +
      ".hp .note{background:var(--soft);border-radius:4px;padding:18px 22px;max-width:860px}.hp .sec.alt .note{background:var(--white)}.hp .note .t{font-weight:700;margin-bottom:4px}.hp .note p:last-child,.hp .note ul:last-child{margin-bottom:0}" +
      ".hp .qt{font-family:var(--fh);font-weight:700;font-size:clamp(20px,2.4cqi,26px);line-height:1.3;color:var(--head);max-width:860px}.hp .who{font-size:13px;color:var(--muted);margin-top:8px}" +
      ".hp .tl{position:relative;margin:0;padding:0 0 0 28px;list-style:none;max-width:860px}.hp .tl:before{content:'';position:absolute;left:8px;top:6px;bottom:6px;width:2px;background:var(--rule)}" +
      ".hp .tl li{position:relative;margin:0 0 18px}.hp .tl li:before{content:'';position:absolute;left:-26px;top:5px;width:14px;height:14px;border-radius:50%;background:var(--white);border:3px solid var(--dark)}" +
      ".hp .tl li.done:before{background:var(--dark)}.hp .tl li.next:before{border-color:var(--accent);background:var(--accent)}.hp .tl li.risk:before{border-color:#b42318}" +
      ".hp .tl .d{font-size:12px;font-weight:700;letter-spacing:.08em;text-transform:uppercase;color:var(--muted)}.hp .tl h3{margin:2px 0 4px}.hp .tl li p{margin:0 0 2px}.hp .tl .who{margin:2px 0 0}" +
      ".hp .steps{display:grid;gap:14px;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));counter-reset:st}.hp .steps .c{position:relative;padding-top:44px}.hp .steps .c:before{counter-increment:st;content:counter(st);position:absolute;left:20px;top:14px;width:24px;height:24px;border-radius:50%;background:var(--dark);color:var(--white);font:700 12px/24px Arial,sans-serif;text-align:center}" +
      ".hp .links{list-style:none;margin:0;padding:0;max-width:860px}.hp .links li{padding:10px 0;border-bottom:1px solid var(--rule)}.hp .links li span{display:block;font-size:13px;color:var(--muted)}" +
      ".hp .srcl{font-size:12px;color:var(--muted);margin-top:14px}" +
      ".hp .foot{padding:26px 24px;background:var(--dark);color:var(--onDark);font-size:12px}.hp .foot .in{max-width:1040px;margin:0 auto;display:flex;justify-content:space-between;gap:16px;flex-wrap:wrap;align-items:center}.hp .foot img{height:18px;width:auto;display:block}" +
      "@media print{.hp .toc{display:none}.hp .sec{break-inside:avoid-page}}";
  }
  function pageBlocks(list) {
    return arr(list).map(function (b) {
      var o = '';
      if (typeof b === 'string') o = '<p>' + md(b) + '</p>';
      else if (b.p) o = arr(b.p).map(function (x) { return '<p>' + md(x) + '</p>'; }).join('');
      else if (b.b || b.ul) o = bullets(b.b || b.ul);
      else if (b.ol) o = '<ol>' + arr(b.ol).map(function (x) { return '<li>' + md(x) + '</li>'; }).join('') + '</ol>';
      else if (b.table) o = '<div class="tw">' + table(b.table) + '</div>';
      else if (b.cards || b.stats) {
        var cs = arr(b.cards || b.stats); if (b.stats) cs = cs.map(function (x) { return typeof x === 'string' ? x : { big: x.v || x.big, p: x.l || x.p, src: x.s || x.src, s: x.st || x.style, h: x.h }; });
        o = '<div class="grid"' + (b.cols ? ' style="grid-template-columns:repeat(' + b.cols + ',minmax(0,1fr))"' : '') + '>' + cs.map(card).join('') + '</div>';
      }
      else if (b.note) { var n = typeof b.note === 'object' && !Array.isArray(b.note) ? b.note : { b: b.note }; o = '<div class="note">' + (n.h ? '<div class="t">' + md(n.h) + '</div>' : '') + (Array.isArray(n.b) ? bullets(n.b) : '<p>' + md(n.b || '') + '</p>') + '</div>'; }
      else if (b.quote) o = '<div class="qt">' + md(b.quote) + '</div>' + (b.who ? '<div class="who">' + md(b.who) + '</div>' : '');
      else if (b.timeline) o = '<ol class="tl">' + arr(b.timeline).map(function (t) { return '<li class="' + esc(t.s || '') + '">' + (t.d ? '<div class="d">' + md(t.d) + '</div>' : '') + (t.h ? '<h3>' + md(t.h) + '</h3>' : '') + arr(t.p).map(function (x) { return '<p>' + md(x) + '</p>'; }).join('') + (t.who ? '<div class="who">' + md(t.who) + '</div>' : '') + '</li>'; }).join('') + '</ol>';
      else if (b.steps) o = '<div class="steps">' + arr(b.steps).map(function (t) { return '<div class="c">' + (t.h ? '<h3>' + md(t.h) + '</h3>' : '') + arr(t.p).map(function (x) { return '<p>' + md(x) + '</p>'; }).join('') + '</div>'; }).join('') + '</div>';
      else if (b.links) o = '<ul class="links">' + arr(b.links).map(function (l) { return '<li>' + (l.url ? '<a href="' + esc(l.url) + '" target="_blank" rel="noopener">' + md(l.t || l.url) + '</a>' : md(l.t || '')) + (l.d ? '<span>' + md(l.d) + '</span>' : '') + '</li>'; }).join('') + '</ul>';
      else if (b.src) o = '<div class="srcl">Source: ' + md(b.src) + '</div>';
      else if (b.html) o = String(b.html).replace(/<\/?(script|iframe|object|embed|link|meta|style)[^>]*>/gi, '').replace(/\sstyle="[^"]*"/gi, '');
      return o ? '<div class="blk">' + o + '</div>' : '';
    }).join('');
  }
  function pagem(cfg, T) {
    var ui = shell(cfg, T, 'page'), secs = arr(cfg.sections);
    var L = [T.img.footLDark || T.img.coverL, T.img.footRDark || T.img.coverR];
    var html = '<div class="hp"><header class="hero"><div class="in"><div class="lg">' + (L[0] ? '<img src="' + L[0] + '" alt="">' : '<span></span>') + (L[1] ? '<img src="' + L[1] + '" alt="">' : '') + '</div>' +
      (cfg.k ? '<div class="k">' + md(cfg.k) + '</div>' : '') + '<h1>' + md(cfg.title || 'Untitled page') + '</h1>' + (cfg.sub ? '<p class="sub">' + md(cfg.sub) + '</p>' : '') +
      '<div class="meta">' + md([cfg.date, cfg.draft === false ? '' : 'Draft from source-bound records. Not reviewed. Not approved.'].filter(Boolean).join(' · ')) + '</div></div></header>' +
      (secs.length > 2 && cfg.nav !== false ? '<nav class="toc"><div class="in">' + secs.map(function (s, i) { return '<a href="#s' + (i + 1) + '">' + md(s.nav || s.h || 'Section ' + (i + 1)) + '</a>'; }).join('') + '</div></nav>' : '') +
      secs.map(function (s, i) { return '<section class="sec' + (i % 2 ? ' alt' : '') + '" id="s' + (i + 1) + '"><div class="in">' + (s.k ? '<div class="k">' + md(s.k) + '</div>' : '') + (s.h ? '<h2>' + md(s.h) + '</h2>' : '') + (s.lede ? '<p class="lede">' + md(s.lede) + '</p>' : '') + pageBlocks(s.blocks) + '</div></section>'; }).join('') +
      '<footer class="foot"><div class="in"><span>' + esc(cfg.footer || (T.name + (T.agency ? ' · ' + T.agency : '') + (cfg.draft === false ? '' : ' · ' + DRAFT))) + '</span>' + (L[1] ? '<img src="' + L[1] + '" alt="">' : '') + '</div></footer></div>';
    fontsReady(T).then(function () {
      ui.host.classList.add('scroll'); ui.host.innerHTML = '<div class="hcpv">' + html + '</div>';
      var pv = ui.host.firstElementChild, W = { d: '', t: '834px', m: '390px' };
      function width(k) {
        k = W.hasOwnProperty(k) ? k : 'd'; ui.state.width = k; pv.style.maxWidth = W[k]; pv.classList.toggle('dev', k !== 'd'); ui.host.style.padding = k === 'd' ? '0' : '20px 16px';
        ui.bar.querySelectorAll('[data-w]').forEach(function (b) { b.classList.toggle('on', b.getAttribute('data-w') === k); });
      }
      ui.bar.querySelectorAll('[data-w]').forEach(function (b) { b.addEventListener('click', function () { width(b.getAttribute('data-w')); }); });
      width(cfg._width);
      ui.host.querySelectorAll('.toc a').forEach(function (a) { a.addEventListener('click', function (e) { var t = ui.host.querySelector(a.getAttribute('href')); if (t) { e.preventDefault(); t.scrollIntoView({ behavior: 'smooth', block: 'start' }); } }); });
      ui.st.textContent = secs.length + ' sections · ' + T.name; APP.go = null;
      wire(ui, cfg, T, function () { return []; }, function () { });
    }).catch(function (e) { fail(ui, e); });
  }
  function fail(ui, e) { ui.st.textContent = 'Error'; ui.warn.hidden = false; ui.warn.textContent = 'Could not draw: ' + (e && e.message || e); if (window.console) console.error(e); }
  window.HC.version = VERSION; window.HC.toPptx = toPptx; window.HC.toPdf = toPdf; window.HC.toDocx = toDocx; window.HC.mmPage = window.mmPage; window.mmStudio = window.HC;
})();
