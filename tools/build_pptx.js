#!/usr/bin/env node
/* Собирает presentation.pptx из index.html: текст, таблицы и схемы — редактируемые объекты.
   Нужны: playwright, pptxgenjs, sharp, jszip. Запуск: node tools/build_pptx.js */
const path = require('path'), fs = require('fs');
const { chromium } = require('playwright');
const Pptx = require('pptxgenjs'), sharp = require('sharp'), JSZip = require('jszip');
const root = path.resolve(__dirname, '..');
const deck = JSON.parse(fs.readFileSync(path.join(root, 'project/deck.json'), 'utf8'));
const out = path.join(root, 'presentation.pptx');
const FONT = 'Arial';
const THEME = { dk1: '0F1F2C', lt1: 'F3F5F1', dk2: '44525E', lt2: 'E4EBE6', accent1: '0A7A55',
  accent2: 'F2B134', accent3: 'B4410C', accent4: '8DA4B8', accent5: '075E41', accent6: 'C9D3CE',
  hlink: '0A7A55', folHlink: '44525E' };

// ---------- выполняется в браузере: снимает геометрию и стили ----------
function extract() {
  const vis = c => c && c !== 'transparent' && !/, 0\)$/.test(c);
  const px = v => parseFloat(v) || 0;
  return [...document.querySelectorAll('.slide-frame > section')].map(sec => {
    const o = sec.getBoundingClientRect(), items = [];
    const box = e => { const r = e.getBoundingClientRect(); return { x: r.x - o.x, y: r.y - o.y, w: r.width, h: r.height }; };
    const runs = el => {
      const res = [];
      const go = n => {
        if (n.nodeType === 3) {
          const s = getComputedStyle(n.parentElement);
          let t = n.textContent.replace(/[ \n\t]+/g, ' ');
          if (s.textTransform === 'uppercase') t = t.toUpperCase();
          if (t) res.push({ t, color: s.color, bold: +s.fontWeight >= 600, size: px(s.fontSize), sp: px(s.letterSpacing) });
        } else if (n.nodeName === 'BR') res.push({ br: true });
        else if (n.nodeType === 1) n.childNodes.forEach(go);
      };
      go(el);
      if (res.length) { if (res[0].t) res[0].t = res[0].t.trimStart(); const l = res[res.length - 1]; if (l.t) l.t = l.t.trimEnd(); }
      return res.filter(r => r.br || r.t);
    };
    const para = el => { const s = getComputedStyle(el); return { runs: runs(el), align: s.textAlign, lh: px(s.lineHeight), after: px(s.marginBottom), nowrap: s.whiteSpace === 'nowrap' }; };
    const pad = s => [px(s.paddingLeft), px(s.paddingRight), px(s.paddingBottom), px(s.paddingTop)];
    const isLeaf = el => [...el.childNodes].some(n => n.nodeType === 3 && n.textContent.trim());
    const shape = (el, s) => ({ k: 'shape', ...box(el), fill: vis(s.backgroundColor) ? s.backgroundColor : null, opacity: +s.opacity,
      r: px(s.borderTopLeftRadius), bt: px(s.borderTopWidth), bl: px(s.borderLeftWidth), br: px(s.borderRightWidth),
      dash: s.borderTopStyle === 'dashed', ct: s.borderTopColor, cl: s.borderLeftColor });
    const svg = el => {
      const b = box(el);
      for (const e of el.querySelectorAll('line,rect,circle,polygon,path')) {
        const s = getComputedStyle(e), n = a => +e.getAttribute(a) || 0;
        let op = 1; for (let q = e; q !== el; q = q.parentElement) op *= +getComputedStyle(q).opacity;
        const it = { k: 'svg', tag: e.tagName, ox: b.x, oy: b.y, op, fill: s.fill === 'none' ? null : s.fill,
          stroke: s.stroke === 'none' ? null : s.stroke, sw: px(s.strokeWidth), dash: s.strokeDasharray !== 'none' };
        if (it.tag === 'line') it.pts = [[n('x1'), n('y1')], [n('x2'), n('y2')]];
        if (it.tag === 'rect') Object.assign(it, { x: n('x'), y: n('y'), w: n('width'), h: n('height'), r: n('rx') });
        if (it.tag === 'circle') Object.assign(it, { x: n('cx') - n('r'), y: n('cy') - n('r'), w: 2 * n('r'), h: 2 * n('r') });
        if (it.tag === 'polygon') it.pts = e.getAttribute('points').trim().split(/\s+/).map(p => p.split(',').map(Number));
        if (it.tag === 'path') {
          let x = 0, y = 0; it.pts = [];
          for (const m of e.getAttribute('d').matchAll(/([A-Za-z])([^A-Za-z]*)/g)) {
            const v = m[2].trim().split(/[\s,]+/).filter(Boolean).map(Number);
            if ('ML'.includes(m[1])) [x, y] = v; else if (m[1] === 'H') x = v[0]; else if (m[1] === 'V') y = v[0];
            else if ('Zz'.includes(m[1])) { it.closed = true; continue; } else throw new Error('path ' + m[1]);
            it.pts.push([x, y]);
          }
        }
        items.push(it);
      }
    };
    const walk = el => {
      const tag = el.tagName.toLowerCase(), s = getComputedStyle(el);
      if (tag === 'aside' || s.display === 'none') return;
      if (el.classList.contains('logo-badge')) return;
      if (tag === 'svg') return svg(el);
      if (tag === 'img') { items.push({ k: 'img', ...box(el), src: el.getAttribute('src'), alt: el.alt, r: px(s.borderTopLeftRadius) }); return; }
      if (tag === 'table') {
        const rows = [...el.rows].map(r => ({ h: r.getBoundingClientRect().height, cells: [...r.cells].map(c => { const cs = getComputedStyle(c);
          return { ...para(c), fill: cs.backgroundColor, pad: pad(cs), line: px(cs.borderBottomWidth) ? cs.borderBottomColor : null }; }) }));
        items.push({ k: 'table', ...box(el), rows, cols: [...el.rows[0].cells].map(c => c.getBoundingClientRect().width) }); return;
      }
      if (tag === 'h1' || tag === 'h2') { items.push({ k: 'title', ...box(el), ...para(el) }); return; }
      if (el.classList.contains('eyebrow') && el.parentElement === sec) { items.push({ k: 'eyebrow', ...box(el), ...para(el) }); return; }
      if (s.backgroundImage.includes('gradient')) { items.push({ k: 'gradient', ...box(el) }); return; }
      const has = vis(s.backgroundColor) || px(s.borderTopWidth) || px(s.borderLeftWidth);
      const sh = el !== sec && has ? shape(el, s) : null;
      const pd = pad(s); pd[0] += px(s.borderLeftWidth); pd[1] += px(s.borderRightWidth); pd[3] += px(s.borderTopWidth); pd[2] += px(s.borderBottomWidth);
      const mid = s.display === 'flex' && (s.alignItems === 'center' || s.justifyContent === 'center');
      if (isLeaf(el)) {
        const p = para(el); if (el.classList.contains('badge')) p.align = 'center';
        if (sh) items.push({ ...sh, paras: [p], pad: pd, mid });
        else items.push({ k: 'text', ...box(el), pad: pd, paras: [p] });
        return;
      }
      if (el.classList.contains('node')) { items.push({ ...sh, paras: [...el.children].map(para), pad: pd, mid: true }); return; }
      if (tag === 'ul') { items.push({ k: 'text', ...box(el), pad: [0, 0, 0, 0], bullet: pd[0], paras: [...el.children].map(para) }); return; }
      if (sh) items.push(sh);
      [...el.children].forEach(walk);
    };
    walk(sec);
    return { id: sec.id, bg: getComputedStyle(sec).backgroundColor, dark: sec.classList.contains('dark'),
      logo: (sec.querySelector('.logo-badge img') || { getAttribute: () => null }).getAttribute('src'),
      notes: (sec.querySelector('aside') || {}).textContent || '', items };
  });
}

// ---------- сборка ----------
const I = v => v / 144, P = v => v / 2;               // px слайда 1920 → дюймы и пункты
const rgb = c => { const m = c.match(/[\d.]+/g).map(Number); return { hex: m.slice(0, 3).map(v => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase(), a: m[3] ?? 1 }; };

(async () => {
  const b = await chromium.launch(), page = await b.newPage({ viewport: { width: 1920, height: 1080 } });
  await page.goto('file://' + path.join(root, 'index.html'));
  await page.addStyleTag({ content: `*{font-family:${FONT}!important;animation:none!important}.card h3{margin-right:-14px}` });
  const slides = await page.evaluate(extract);
  await b.close();

  const pres = new Pptx();
  pres.layout = 'LAYOUT_WIDE'; pres.title = deck.title; pres.lang = 'ru-RU';
  pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
  const names = { dk1: 'text1', lt1: 'background1', dk2: 'text2', lt2: 'background2' };
  const byHex = {}; for (const k of Object.keys(THEME).slice(0, 10)) byHex[THEME[k]] = pres.SchemeColor[names[k] || k];
  const col = c => { const { hex } = rgb(c); return byHex[hex] || hex; };
  const fill = (c, op = 1) => ({ color: col(c), transparency: Math.round(100 * (1 - rgb(c).a * op)) });
  const asset = src => path.join(root, src);

  const T = (p, bullet) => p.runs.filter(r => r.t).map((r, i, a) => ({ text: r.t, options: {
    color: col(r.color), bold: r.bold, fontSize: P(r.size), ...(r.sp ? { charSpacing: P(r.sp) } : {}),
    align: p.align === 'center' ? 'center' : p.align === 'right' ? 'right' : 'left', lineSpacing: P(p.lh),
    ...(bullet ? { bullet: { indent: P(bullet) } } : {}), paraSpaceAfter: P(p.after), breakLine: i === a.length - 1 } }));
  const paras = (ps, bullet) => { const r = ps.flatMap(p => T(p, bullet)); r[r.length - 1].options.breakLine = false; return r; };

  // макеты: рамка слайда, заголовок, надзаголовок, логотип
  const layoutOf = {};
  for (const s of slides) {
    const t = s.items.find(i => i.k === 'title'), e = s.items.find(i => i.k === 'eyebrow');
    const key = s.id === deck.cover ? 'Титул' : rgb(s.bg).hex === THEME.lt2 ? 'Контент — акцентный фон' : 'Контент — светлый фон';
    s.layout = key; if (layoutOf[key]) continue; layoutOf[key] = 1;
    const ph = (name, type, i, h) => ({ placeholder: { options: { name, type, x: I(i.x), y: I(i.y), w: I(i.w), h: I(h), margin: 0, align: 'left', valign: 'top',
      fontSize: P(i.runs[0].size), bold: true, color: col(i.runs[0].color), lineSpacing: P(i.lh), ...(name === 'eyebrow' ? { charSpacing: 1 } : {}) }, text: '' } });
    const objects = [ph('title', 'title', t, key === 'Титул' ? t.h : 132), ph('eyebrow', 'body', e, e.h)];
    if (s.logo) objects.push({ image: { path: asset(s.logo), x: I(1536), y: I(36), w: I(256), h: I(81) } });
    pres.defineSlideMaster({ title: key, background: { color: rgb(s.bg).hex }, objects });
  }

  const starts = Object.values(deck.sections); let section;
  for (const s of slides) {
    const st = starts.find(x => x.start === s.id);
    if (st) { section = st.description; pres.addSection({ title: section }); }
    const sl = pres.addSlide({ masterName: s.layout, sectionTitle: section });
    let n = 0; const nm = k => `${k} ${++n}`;
    for (const it of s.items) {
      const pos = { x: I(it.x), y: I(it.y), w: I(it.w), h: I(it.h) };
      if (it.k === 'title' || it.k === 'eyebrow') { sl.addText(it.runs.map(r => r.t || '\n').join(''), { placeholder: it.k }); continue; }
      if (it.k === 'img') {
        const f = asset(it.src), W = Math.round(it.w * 1.6), H = Math.round(it.h * 1.6); let data;
        if (f.endsWith('.webp')) // анимированный логотип: PowerPoint не читает webp
          data = 'image/gif;base64,' + (await sharp(f, { animated: true }).resize({ width: 840 }).flatten({ background: '#' + THEME.dk1 }).gif({ effort: 8, dither: 0.6 }).toBuffer()).toString('base64');
        else data = 'image/jpeg;base64,' + (await sharp(f).resize(W, H, { fit: 'cover' }).jpeg({ quality: 88 }).toBuffer()).toString('base64');
        sl.addImage({ data, ...pos, altText: it.alt, objectName: it.r ? `rounded-${Math.round(it.r / Math.min(it.w, it.h) * 100000)}` : nm('Изображение') }); continue;
      }
      if (it.k === 'gradient') {
        const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="320" height="8"><defs><linearGradient id="g"><stop offset="0" stop-color="#0F1F2C"/><stop offset="1" stop-color="#0F1F2C" stop-opacity="0"/></linearGradient></defs><rect width="320" height="8" fill="url(#g)"/></svg>`;
        sl.addImage({ data: 'image/png;base64,' + (await sharp(Buffer.from(svg)).png().toBuffer()).toString('base64'), ...pos, x: pos.x - 0.02, altText: '', objectName: nm('Затемнение') }); continue;
      }
      if (it.k === 'table') {
        const none = { type: 'none' };
        sl.addTable(it.rows.map(r => r.cells.map(c => ({ text: paras([c]), options: { fill: fill(c.fill), valign: 'top',
          margin: [c.pad[3], c.pad[1], c.pad[2], c.pad[0]].map(I),
          border: [none, none, c.line ? { type: 'solid', pt: 0.75, color: rgb(c.line).hex } : none, none] } }))),
          { x: pos.x, y: pos.y, w: pos.w, colW: it.cols.map(I), rowH: it.rows.map(r => I(r.h)), objectName: nm('Таблица') }); continue;
      }
      if (it.k === 'svg') {
        const line = it.stroke ? { color: col(it.stroke), width: P(it.sw), ...(it.dash ? { dashType: 'dash' } : {}) } : undefined;
        const f = it.fill && it.tag !== 'line' ? { fill: fill(it.fill, it.op) } : {};
        if (it.pts) {
          const xs = it.pts.map(p => p[0]), ys = it.pts.map(p => p[1]), x = Math.min(...xs), y = Math.min(...ys), w = Math.max(...xs) - x, h = Math.max(...ys) - y;
          const g = { x: I(it.ox + x), y: I(it.oy + y), w: I(w), h: I(h) };
          if (it.tag === 'line') { const [p, q] = it.pts; sl.addShape('line', { ...g, line, flipV: (q[0] - p[0]) * (q[1] - p[1]) < 0, objectName: nm('Линия') }); }
          else sl.addShape('custGeom', { ...g, ...f, line, objectName: nm('Контур'),
            points: [...it.pts.map((p, i) => ({ x: I(p[0] - x), y: I(p[1] - y), ...(i ? {} : { moveTo: true }) })), ...(it.tag === 'polygon' || it.closed ? [{ close: true }] : [])] });
        } else {
          const g = { x: I(it.ox + it.x), y: I(it.oy + it.y), w: I(it.w), h: I(it.h) };
          sl.addShape(it.tag === 'circle' ? 'ellipse' : it.r ? 'roundRect' : 'rect', { ...g, ...f, line, ...(it.r ? { rectRadius: I(it.r) } : {}), objectName: nm('Фигура') });
        }
        continue;
      }
      if (it.k === 'shape') {
        const full = it.bt && it.bl && it.br, kind = it.r >= it.w / 2 && it.r >= it.h / 2 ? 'ellipse' : it.r ? 'roundRect' : 'rect';
        const g = { ...pos }, rr = it.r && kind === 'roundRect' ? { rectRadius: I(it.r) } : {};
        if (!full && it.bt && !it.fill) { sl.addShape('line', { x: g.x, y: g.y + I(it.bt) / 2, w: g.w, h: 0, line: { color: col(it.ct), width: P(it.bt), ...(it.dash ? { dashType: 'dash' } : {}) }, objectName: nm('Линия') }); continue; }
        if (!full && it.bt) { sl.addShape(kind, { ...g, ...rr, h: Math.min(g.h, I(it.bt + 2 * it.r)), fill: fill(it.ct), objectName: nm('Кромка') }); g.y += I(it.bt); g.h -= I(it.bt); }
        if (!full && it.bl) { const only = !it.fill; sl.addShape(only ? 'rect' : kind, { ...g, ...(only ? { w: I(it.bl) } : { ...rr, w: I(it.bl + 2 * it.r) }), fill: fill(it.cl), objectName: nm('Кромка') }); g.x += I(it.bl); g.w -= I(it.bl); }
        const line = full ? { line: { color: col(it.ct), width: P(it.bt), ...(it.dash ? { dashType: 'dash' } : {}) } } : {};
        if (full) { const d = I(it.bt) / 2; g.x += d; g.y += d; g.w -= 2 * d; g.h -= 2 * d; }
        if (!it.fill && !full) continue;
        const o = { ...g, ...rr, ...line, ...(it.fill ? { fill: fill(it.fill, it.opacity) } : {}), objectName: nm('Блок') };
        if (it.paras) {
          const m = it.pad.slice(); if (!full) { m[0] -= it.bl; m[3] -= it.bt; }
          // pptxgenjs: порядок [лево, право, низ, верх], пункты
          sl.addText(paras(it.paras), { ...o, shape: kind, margin: m.map(v => P(kind === 'ellipse' ? 0 : v * 0.8)), valign: 'middle' });
        } else sl.addShape(kind, o);
        continue;
      }
      // обычный текст: запас по ширине, чтобы строки не переносились иначе
      const p = it.paras[0], slack = I(p.nowrap ? 24 : 0), c = p.align === 'center' ? 0.5 : p.align === 'right' ? 1 : 0;
      sl.addText(paras(it.paras, it.bullet), { ...pos, x: pos.x - slack * c + I(it.pad[0]), w: pos.w - I(it.pad[0] + it.pad[1]) + slack, isTextBox: true, margin: 0, valign: 'top', wrap: !p.nowrap, objectName: nm('Текст') });
    }
    if (s.notes) sl.addNotes(s.notes.trim());
  }
  await pres.writeFile({ fileName: out });

  // тема (цвета) и скруглённые углы фотографий
  const zip = await JSZip.loadAsync(fs.readFileSync(out));
  for (const f of Object.keys(zip.files)) {
    if (/^ppt\/theme\/theme\d+\.xml$/.test(f)) {
      let x = await zip.file(f).async('string');
      for (const [k, v] of Object.entries(THEME)) x = x.replace(new RegExp(`<a:${k}>.*?</a:${k}>`, 's'), `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`);
      zip.file(f, x);
    } else if (/^ppt\/slides\/slide\d+\.xml$/.test(f)) {
      let x = await zip.file(f).async('string');
      x = x.replace(/<p:pic>.*?<\/p:pic>/gs, m => { const r = m.match(/name="rounded-(\d+)"/); return r ? m.replace(/name="rounded-\d+"/, 'name="Фото"').replace(/<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom>/, `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${r[1]}"/></a:avLst></a:prstGeom>`) : m; });
      zip.file(f, x);
    }
  }
  for (const f of Object.keys(zip.files)) if (zip.files[f].dir) delete zip.files[f]; // без записей-папок
  fs.writeFileSync(out, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`presentation.pptx: ${slides.length} слайдов`);
})().catch(e => { console.error(e); process.exit(1); });
