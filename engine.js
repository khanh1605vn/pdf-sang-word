/* Bộ máy chuyển PDF Toán → Word, chạy hoàn toàn trong trình duyệt.
   Dùng pdf.js (đọc PDF), docx (tạo Word), Tesseract.js (nhận dạng chữ trang scan). */
(function () {
  'use strict';

  const LIB = Object.assign({
    pdf: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
    pdfWorker: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
    docx: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js',
    tess: 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js',
    tessWorker: 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/worker.min.js',
    tessCore: 'https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.1',
    vie: 'ocr-vie.js'
  }, window.LIB_OVERRIDE || {});

  const loaded = {};
  function loadScript(src) {
    if (!loaded[src]) loaded[src] = new Promise((ok, no) => {
      const s = document.createElement('script');
      s.src = src; s.onload = ok; s.onerror = () => no(new Error('Không tải được thư viện: ' + src));
      document.head.appendChild(s);
    });
    return loaded[src];
  }
  async function ready() {
    await Promise.all([loadScript(LIB.pdf), loadScript(LIB.docx)]);
    pdfjsLib.GlobalWorkerOptions.workerSrc = LIB.pdfWorker;
  }

  /* ---------- ký hiệu toán trong phông Symbol (vùng mã riêng) ---------- */
  const SYM = {0x2D:'−',0xA2:'′',0xA3:'≤',0xA5:'∞',0xAE:'→',0xB0:'°',0xB1:'±',0xB3:'≥',0xB4:'×',0xB5:'∝',0xB6:'∂',0xB7:'•',0xB8:'÷',0xB9:'≠',0xBA:'≡',0xBB:'≈',0xC6:'∅',0xC7:'∩',0xC8:'∪',0xC9:'⊃',0xCA:'⊇',0xCC:'⊂',0xCD:'⊆',0xCE:'∈',0xCF:'∉',0xD0:'∠',0xD6:'√',0xD7:'⋅',0xD8:'¬',0xD9:'∧',0xDA:'∨',0xDB:'⇔',0xDE:'⇒',0xE5:'∑',0x5E:'⊥',0x5C:'∴',0x70:'π',0x61:'α',0x62:'β',0x67:'γ',0x64:'δ',0x44:'Δ',0x6A:'φ',0x6C:'λ',0x6D:'μ',0x71:'θ',0x73:'σ',0x77:'ω',0x57:'Ω',0x53:'Σ',0x50:'Π'};
  function fixStr(s) {
    return s.replace(/[\uF020-\uF0FF]/g, c => { const k = c.charCodeAt(0) - 0xF000; return SYM[k] || String.fromCharCode(k); })
            .replace(/\u221A/g, '√');
  }

  /* ---------- tiện ích hình học ---------- */
  const cx = it => (it.x0 + it.x1) / 2;
  const ovX = (a, b) => Math.max(0, Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0));
  const median = a => { if (!a.length) return 0; const s = a.slice().sort((x, y) => x - y); return s[s.length >> 1]; };

  let measureCtx = null;
  function splitAtRoot(it) {
    if (it.s.indexOf('√') < 0 || it.s.length === 1) return [it];
    if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
    measureCtx.font = '100px serif';
    const parts = it.s.split(/(√)/).filter(Boolean);
    const ws = parts.map(p => measureCtx.measureText(p).width || 50);
    const tot = ws.reduce((a, b) => a + b, 0), k = (it.x1 - it.x0) / tot;
    let x = it.x0; const out = [];
    parts.forEach((p, i) => { const w = ws[i] * k; out.push(Object.assign({}, it, { s: p, x0: x, x1: x + w })); x += w; });
    return out;
  }

  function splitAtX(it, x) {
    if (it.k !== 't' || x <= it.x0 + 0.5 || x >= it.x1 - 0.5 || it.s.length < 2) return null;
    if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
    measureCtx.font = '100px serif';
    const chars = Array.from(it.s), ws = chars.map(c => measureCtx.measureText(c).width || 50);
    const k = (it.x1 - it.x0) / ws.reduce((a, b) => a + b, 0);
    let acc = it.x0, cut = 0;
    for (; cut < chars.length; cut++) { if (acc + ws[cut] * k / 2 > x) break; acc += ws[cut] * k; }
    if (cut <= 0 || cut >= chars.length) return null;
    return [Object.assign({}, it, { s: chars.slice(0, cut).join(''), x1: acc }), Object.assign({}, it, { s: chars.slice(cut).join(''), x0: acc })];
  }

  /* ---------- chữ ---------- */
  async function getTextItems(page, vp) {
    const tc = await page.getTextContent();
    const out = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const tx = pdfjsLib.Util.transform(vp.transform, it.transform);
      const fs = Math.hypot(tx[2], tx[3]);
      if (fs < 2 || Math.abs(tx[1]) > 0.2 * fs) continue;
      let name = '';
      try { const f = page.commonObjs.get(it.fontName); name = (f && (f.name || f.loadedName)) || ''; } catch (e) { /* phông chưa nạp */ }
      const st = (tc.styles && tc.styles[it.fontName]) || {};
      const fam = name + ' ' + (st.fontFamily || '');
      const x0 = tx[4], w = it.width * vp.scale, base = tx[5];
      const item = {
        k: 't', s: fixStr(it.str).normalize('NFC'), x0, x1: x0 + Math.max(w, 0.3 * fs), base, fs,
        top: base - 0.78 * fs, bot: base + 0.22 * fs,
        b: /bold|black|heavy|semibold|demi|,B\b|cmbx|cmb\d|bx\d/i.test(fam),
        i: /italic|oblique|,I\b|cmti|cmmi|cmsl/i.test(fam)
      };
      // bỏ chữ bị vẽ chồng hai lần (đậm giả)
      const dup = out.find(o => o.s === item.s && Math.abs(o.x0 - item.x0) < 0.6 && Math.abs(o.base - item.base) < 0.6);
      if (dup) { dup.b = true; continue; }
      out.push(...splitAtRoot(item));
    }
    return out;
  }

  /* ---------- nét vẽ và ảnh trong trang ---------- */
  function getGraphics(opList, vp) {
    const OPS = pdfjsLib.OPS, U = pdfjsLib.Util;
    const fn = opList.fnArray, ar = opList.argsArray, out = [];
    let st = { ctm: [1, 0, 0, 1, 0, 0], lw: 1, fW: false, sW: false };
    const stack = [];
    const STROKE = new Set([OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke]);
    const FILL = new Set([OPS.fill, OPS.eoFill, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke]);
    const IMG = new Set([OPS.paintImageXObject, OPS.paintInlineImageXObject, OPS.paintImageMaskXObject, OPS.paintJpegXObject,
      OPS.paintImageXObjectRepeat, OPS.paintImageMaskXObjectRepeat, OPS.paintSolidColorImageMask, OPS.paintInlineImageXObjectGroup, OPS.paintImageMaskXObjectGroup].filter(x => x !== undefined));
    const white = a => a && a[0] > 245 && a[1] > 245 && a[2] > 245;
    const box = (pts, pad) => {
      let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
      for (const p of pts) { x0 = Math.min(x0, p[0]); x1 = Math.max(x1, p[0]); y0 = Math.min(y0, p[1]); y1 = Math.max(y1, p[1]); }
      return { x0: x0 - pad, y0: y0 - pad, x1: x1 + pad, y1: y1 + pad };
    };
    for (let i = 0; i < fn.length; i++) {
      const f = fn[i], a = ar[i];
      if (f === OPS.save) stack.push(Object.assign({}, st, { ctm: st.ctm.slice() }));
      else if (f === OPS.restore) { if (stack.length) st = stack.pop(); }
      else if (f === OPS.transform) st.ctm = U.transform(st.ctm, a);
      else if (f === OPS.paintFormXObjectBegin) { stack.push(Object.assign({}, st, { ctm: st.ctm.slice() })); if (a && a[0]) st.ctm = U.transform(st.ctm, a[0]); }
      else if (f === OPS.paintFormXObjectEnd) { if (stack.length) st = stack.pop(); }
      else if (f === OPS.setLineWidth) st.lw = a[0];
      else if (f === OPS.setFillRGBColor) st.fW = white(a);
      else if (f === OPS.setStrokeRGBColor) st.sW = white(a);
      else if (f === OPS.constructPath) {
        const nf = fn[i + 1];
        const stroke = STROKE.has(nf) && !st.sW, fill = FILL.has(nf) && !st.fW;
        if (!stroke && !fill) continue;
        const m = U.transform(vp.transform, st.ctm);
        const sc = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
        const lw = Math.max((st.lw || 0) * sc, 0.4);
        const P = p => U.applyTransform(p, m);
        // tách thành các nét con
        const ops = a[0], co = a[1]; let k = 0; const subs = []; let cur = null;
        for (const op of ops) {
          if (op === OPS.moveTo) { cur = { pts: [P([co[k], co[k + 1]])], curve: false, rect: false }; subs.push(cur); k += 2; }
          else if (op === OPS.lineTo) { if (!cur) { cur = { pts: [], curve: false }; subs.push(cur); } cur.pts.push(P([co[k], co[k + 1]])); k += 2; }
          else if (op === OPS.curveTo) { if (cur) { cur.pts.push(P([co[k], co[k + 1]]), P([co[k + 2], co[k + 3]]), P([co[k + 4], co[k + 5]])); cur.curve = true; } k += 6; }
          else if (op === OPS.curveTo2 || op === OPS.curveTo3) { if (cur) { cur.pts.push(P([co[k], co[k + 1]]), P([co[k + 2], co[k + 3]])); cur.curve = true; } k += 4; }
          else if (op === OPS.rectangle) {
            const x = co[k], y = co[k + 1], w = co[k + 2], h = co[k + 3]; k += 4;
            cur = { pts: [P([x, y]), P([x + w, y]), P([x + w, y + h]), P([x, y + h]), P([x, y])], curve: false, rect: true }; subs.push(cur);
          } else if (op === OPS.closePath) { if (cur && cur.pts.length) cur.pts.push(cur.pts[0]); }
        }
        for (const sp of subs) {
          if (sp.pts.length < 2) continue;
          if (stroke) {
            let axis = !sp.curve; const segs = [];
            for (let j = 1; j < sp.pts.length && axis; j++) {
              const p = sp.pts[j - 1], q = sp.pts[j];
              if (Math.abs(p[1] - q[1]) < 0.6) segs.push({ k: 'h', x0: Math.min(p[0], q[0]), x1: Math.max(p[0], q[0]), y: (p[1] + q[1]) / 2, t: lw });
              else if (Math.abs(p[0] - q[0]) < 0.6) segs.push({ k: 'v', y0: Math.min(p[1], q[1]), y1: Math.max(p[1], q[1]), x: (p[0] + q[0]) / 2, t: lw });
              else axis = false;
            }
            if (axis) {
              for (const s of segs) {
                if (s.k === 'h' && s.x1 - s.x0 >= 1) out.push(Object.assign(s, { y0: s.y - lw / 2, y1: s.y + lw / 2 }));
                else if (s.k === 'v' && s.y1 - s.y0 >= 1) out.push({ k: 'v', x: s.x, t: lw, x0: s.x - lw / 2, x1: s.x + lw / 2, y0: s.y0, y1: s.y1 });
              }
            } else out.push(Object.assign({ k: 'o' }, box(sp.pts, lw / 2)));
          } else {
            const b = box(sp.pts, 0), w = b.x1 - b.x0, h = b.y1 - b.y0;
            if (w < 0.3 && h < 0.3) continue;
            if (h <= 2.5 && w > 4 * h && !sp.curve) out.push({ k: 'h', x0: b.x0, x1: b.x1, y: (b.y0 + b.y1) / 2, t: h, y0: b.y0, y1: b.y1 });
            else if (w <= 2.5 && h > 4 * w && !sp.curve) out.push({ k: 'v', x: (b.x0 + b.x1) / 2, t: w, x0: b.x0, x1: b.x1, y0: b.y0, y1: b.y1 });
            else out.push(Object.assign({ k: sp.rect ? 'r' : 'o' }, b));
          }
        }
      } else if (IMG.has(f)) {
        const m = U.transform(vp.transform, st.ctm);
        out.push(Object.assign({ k: 'img' }, box([[0, 0], [1, 0], [1, 1], [0, 1]].map(p => U.applyTransform(p, m)), 0)));
      }
    }
    // cắt theo trang, bỏ nền phủ cả trang
    const W = vp.width, H = vp.height, res = [];
    for (const g of out) {
      g.x0 = Math.max(0, g.x0); g.y0 = Math.max(0, g.y0); g.x1 = Math.min(W, g.x1); g.y1 = Math.min(H, g.y1);
      if (g.x1 <= g.x0 && g.k !== 'v') continue;
      if (g.y1 <= g.y0 && g.k !== 'h') continue;
      if (g.k !== 'h' && g.k !== 'v' && (g.x1 - g.x0) * (g.y1 - g.y0) > 0.55 * W * H) { if (g.k === 'img') res.push(Object.assign(g, { full: true })); continue; }
      res.push(g);
    }
    return res;
  }

  /* ---------- phân số và căn thức ---------- */
  function detectMath(items, gr, stats) {
    const medFs = median(items.map(i => i.fs)) || 12;
    const vs = gr.filter(g => g.k === 'v');
    const touchesV = L => vs.some(v => v.x >= L.x0 - 2 && v.x <= L.x1 + 2 && v.y0 <= L.y + 2 && v.y1 >= L.y - 2);
    const bars = gr.filter(g => g.k === 'h' && g.t <= 2.6 && g.x1 - g.x0 >= 2).sort((a, b) => (a.x1 - a.x0) - (b.x1 - b.x0));
    for (const L of bars) {
      // căn bậc hai: dấu √ đứng ngay trước gạch trên
      let rad = null;
      for (const it of items) {
        if (it.k === 't' && it.s === '√' && Math.abs(it.x1 - L.x0) < 0.8 * it.fs && L.y > it.base - 2.4 * it.fs && L.y < it.base + 0.6 * it.fs) { rad = it; break; }
      }
      if (rad) {
        // tách chữ dính liền vượt ra ngoài gạch căn
        items = items.flatMap(it => {
          if (it.k === 't' && it !== rad && it.x0 < L.x1 - 0.5 && it.x1 > L.x1 + 0.15 * it.fs && it.top > L.y - 0.5 * it.fs && it.base < L.y + 2.2 * it.fs) return splitAtX(it, L.x1) || [it];
          return [it];
        });
        const body = items.filter(it => it !== rad && cx(it) > L.x0 - 0.5 && cx(it) < L.x1 + 1 &&
          it.top > L.y - 0.5 * it.fs && it.top < L.y + 1.8 * rad.fs && it.base < L.y + 2.2 * Math.max(rad.fs, it.fs));
        if (body.length) {
          const txt = body.filter(b => b.k === 't');
          const base = txt.length ? median(txt.map(b => b.base)) : body[0].base;
          const v = { k: 'rad', body, x0: rad.x0, x1: L.x1, top: Math.min(L.y - L.t, ...body.map(b => b.top)), bot: Math.max(rad.bot, ...body.map(b => b.bot)), base, fs: Math.max(...body.map(b => b.fs)) };
          items = items.filter(it => it !== rad && body.indexOf(it) < 0); items.push(v); L.used = true; stats.rad++;
          continue;
        }
      }
      // phân số: chữ ở trên và dưới một gạch ngang ngắn
      if (touchesV(L)) continue;
      const num = [], den = []; let bad = false;
      for (const it of items) {
        const o = ovX(it, L); if (o <= 0) continue;
        const f = Math.max(it.fs, medFs);
        const above = it.bot <= L.y + 0.3 * f && it.bot >= L.y - 0.8 * f;
        const below = it.top >= L.y - 0.3 * f && it.top <= L.y + 0.6 * f;
        if (!above && !below) continue;
        if (o / Math.max(0.5, it.x1 - it.x0) < 0.6) {
          if ((above && it.bot >= L.y - 0.35 * f) || (below && it.top <= L.y + 0.35 * f)) { bad = true; break; }
          continue;
        }
        (above && !below ? num : below && !above ? den : (it.base < L.y ? num : den)).push(it);
      }
      if (bad || !num.length || !den.length) continue;
      const span = a => Math.max(...a.map(x => x.x1)) - Math.min(...a.map(x => x.x0));
      const fs = Math.max(...num.concat(den).map(x => x.fs));
      if (L.x1 - L.x0 > Math.max(span(num), span(den)) + 3 * fs) continue;
      const gappy = a => { const s = a.slice().sort((p, q) => p.x0 - q.x0); for (let j = 1; j < s.length; j++) if (s[j].x0 - s[j - 1].x1 > 1.5 * fs && Math.abs(s[j].base - s[j - 1].base) < 0.3 * fs) return true; return false; };
      if (gappy(num) || gappy(den)) continue;
      const v = { k: 'frac', num, den, x0: L.x0, x1: L.x1, top: Math.min(...num.map(x => x.top)), bot: Math.max(...den.map(x => x.bot)), base: L.y + 0.3 * fs, fs };
      items = items.filter(it => num.indexOf(it) < 0 && den.indexOf(it) < 0); items.push(v); L.used = true; stats.frac++;
    }
    // gạch chân
    for (const L of gr) {
      if (L.k !== 'h' || L.used || touchesV(L)) continue;
      const over = items.filter(it => it.k === 't' && ovX(it, L) > 0.5 * (it.x1 - it.x0) && L.y >= it.base - 0.05 * it.fs && L.y <= it.base + 0.4 * it.fs);
      if (!over.length) continue;
      const tw = over.reduce((s, it) => s + it.x1 - it.x0, 0);
      if (L.x1 - L.x0 > tw + 3 * over[0].fs) continue;
      over.forEach(it => it.u = true); L.used = true;
    }
    return items;
  }

  /* ---------- gom dòng ---------- */
  function groupLines(items) {
    const real = items.filter(it => it.k === 't').sort((a, b) => b.fs - a.fs || a.base - b.base);
    const virt = items.filter(it => it.k !== 't').sort((a, b) => a.base - b.base);
    const lines = [];
    for (const it of real) {
      let best = null, bd = Infinity;
      for (const L of lines) {
        const d = it.base - L.base;
        const small = it.fs < 0.88 * L.fs;
        const ok = small ? (d > -0.75 * L.fs && d < 0.5 * L.fs) : Math.abs(d) < 0.35 * L.fs;
        if (ok && Math.abs(d) < bd) { bd = Math.abs(d); best = L; }
      }
      if (best) best.items.push(it); else lines.push({ base: it.base, fs: it.fs, items: [it] });
    }
    for (const v of virt) {
      let best = null, bd = Infinity;
      for (const L of lines) if (L.base >= v.top - 1 && L.base <= v.bot + 1) { const d = Math.abs(L.base - v.base); if (d < bd) { bd = d; best = L; } }
      if (best) best.items.push(v); else lines.push({ base: v.base, fs: v.fs, items: [v] });
    }
    for (const L of lines) {
      L.items.sort((a, b) => a.x0 - b.x0);
      L.x0 = Math.min(...L.items.map(i => i.x0)); L.x1 = Math.max(...L.items.map(i => i.x1));
      L.top = Math.min(...L.items.map(i => i.top)); L.bot = Math.max(...L.items.map(i => i.bot));
      L.tokens = tokensOf(L);
    }
    return lines.sort((a, b) => a.base - b.base || a.x0 - b.x0);
  }

  function tokensOf(L) {
    for (let j = 1; j < L.items.length; j++) {
      const a = L.items[j - 1], b = L.items[j];
      if (a.k === 't' && b.k === 't' && /^[\/\u0338]$/.test(a.s.trim()) && /^=/.test(b.s) && b.x0 < a.x1 - 0.1 * b.fs) { b.s = '≠' + b.s.slice(1); b.x0 = Math.min(a.x0, b.x0); L.items.splice(j - 1, 1); j--; }
    }
    const toks = []; let prev = null;
    for (const it of L.items) {
      if (prev && !(it.k === 't' && /^\p{M}+$/u.test(it.s))) {
        const gap = it.x0 - prev.x1, f = L.fs;
        if (gap > 1.6 * f) toks.push({ k: 'tab', x: it.x0 });
        else if (gap > 0.14 * f) {
          const last = toks[toks.length - 1];
          const endsSp = last && last.k === 't' && /\s$/.test(last.s);
          if (!endsSp && !(it.k === 't' && /^\s/.test(it.s))) toks.push(mkText(' ', prev.k === 't' ? prev : it, L));
        }
      }
      if (it.k === 't' && /^\p{M}+$/u.test(it.s) && toks.length && toks[toks.length - 1].k === 't') {
        const last = toks[toks.length - 1]; if (last.s === ' ') toks.pop();
        const prevT = toks[toks.length - 1]; if (prevT && prevT.k === 't') prevT.s = (prevT.s + it.s).normalize('NFC');
        prev = it; continue;
      }
      if (it.k === 't') toks.push(mkText(it.s, it, L));
      else if (it.k === 'frac') toks.push({ k: 'frac', num: lineTokens(it.num), den: lineTokens(it.den) });
      else if (it.k === 'rad') toks.push({ k: 'rad', body: lineTokens(it.body) });
      else if (it.k === 'img') toks.push({ k: 'img', img: it.img });
      prev = it;
    }
    // gộp các đoạn chữ cùng kiểu
    const out = [];
    for (const t of toks) {
      const p = out[out.length - 1];
      if (p && t.k === 't' && p.k === 't' && p.b === t.b && p.i === t.i && p.u === t.u && p.sup === t.sup && p.sub === t.sub && Math.abs(p.fs - t.fs) < 0.6) p.s += t.s;
      else out.push(t);
    }
    out.forEach(t => { if (t.k === 't') t.s = t.s.normalize('NFC'); });
    return out;
  }
  function mkText(s, it, L) {
    const small = it.fs < 0.88 * L.fs;
    const sup = small && L.base - it.base > 0.15 * L.fs;
    const sub = small && !sup && it.base - L.base > 0.08 * L.fs;
    return { k: 't', s: s.replace(/\s{3,}/g, '\t'), b: !!it.b, i: !!it.i, u: !!it.u, sup, sub, fs: sup || sub ? L.fs : it.fs };
  }
  function lineTokens(items) {
    const ls = groupLines(items);
    const out = [];
    ls.forEach((l, i) => { if (i) out.push({ k: 't', s: ' ', fs: l.fs }); out.push(...l.tokens); });
    return out;
  }

  /* ---------- gom nét vẽ thành hình, bảng, khung ---------- */
  function clusterGraphics(gr, gap) {
    const g = gr.filter(x => !x.used);
    const n = g.length, par = g.map((_, i) => i);
    const find = i => { while (par[i] !== i) i = par[i] = par[par[i]]; return i; };
    const idx = g.map((x, i) => i).sort((a, b) => g[a].x0 - g[b].x0);
    for (let a = 0; a < n; a++) {
      const A = g[idx[a]];
      for (let b = a + 1; b < n; b++) {
        const B = g[idx[b]];
        if (B.x0 > A.x1 + gap) break;
        if (B.y0 <= A.y1 + gap && B.y1 >= A.y0 - gap) par[find(idx[a])] = find(idx[b]);
      }
    }
    const groups = {};
    g.forEach((x, i) => { const r = find(i); (groups[r] = groups[r] || []).push(x); });
    return Object.values(groups).map(shapes => ({
      shapes,
      x0: Math.min(...shapes.map(s => s.x0)), y0: Math.min(...shapes.map(s => s.y0)),
      x1: Math.max(...shapes.map(s => s.x1)), y1: Math.max(...shapes.map(s => s.y1))
    }));
  }

  function uniq(vals, tol) {
    const s = vals.slice().sort((a, b) => a - b), out = [];
    for (const v of s) if (!out.length || v - out[out.length - 1] > tol) out.push(v);
    return out;
  }

  function tryTable(C, items) {
    if (C.shapes.some(s => s.k === 'o' || s.k === 'img')) return null;
    const hs = C.shapes.filter(s => s.k === 'h'), vs = C.shapes.filter(s => s.k === 'v');
    C.shapes.filter(s => s.k === 'r').forEach(r => {
      // ô tô nền: coi như viền
      hs.push({ x0: r.x0, x1: r.x1, y: r.y0 }, { x0: r.x0, x1: r.x1, y: r.y1 });
      vs.push({ y0: r.y0, y1: r.y1, x: r.x0 }, { y0: r.y0, y1: r.y1, x: r.x1 });
    });
    const ys = uniq(hs.map(h => h.y), 2), xs = uniq(vs.map(v => v.x), 2);
    if (ys.length < 2 || xs.length < 2) return null;
    const inside = items.filter(it => cx(it) > xs[0] && cx(it) < xs[xs.length - 1] && (it.top + it.bot) / 2 > ys[0] && (it.top + it.bot) / 2 < ys[ys.length - 1]);
    const R = ys.length - 1, K = xs.length - 1;
    if (R * K === 1) return inside.length ? { frame: true, inside } : null;
    const hasV = (x, y0, y1) => vs.some(v => Math.abs(v.x - x) < 2 && v.y0 <= y0 + 1 && v.y1 >= y1 - 1);
    const hasH = (y, x0, x1) => hs.some(h => Math.abs(h.y - y) < 2 && h.x0 <= x0 + 1 && h.x1 >= x1 - 1);
    const own = Array.from({ length: R }, () => Array(K).fill(false));
    const cells = [];
    for (let r = 0; r < R; r++) for (let c = 0; c < K; c++) {
      if (own[r][c]) continue;
      let cs = 1, rs = 1;
      const midY = (ys[r] + ys[r + 1]) / 2, midX = (xs[c] + xs[c + 1]) / 2;
      while (c + cs < K && !hasV(xs[c + cs], midY - 1, midY + 1)) cs++;
      while (r + rs < R && !hasH(ys[r + rs], midX - 1, midX + 1)) rs++;
      for (let i = r; i < r + rs; i++) for (let j = c; j < c + cs; j++) own[i][j] = true;
      const box = { x0: xs[c], x1: xs[c + cs], y0: ys[r], y1: ys[r + rs] };
      const its = inside.filter(it => cx(it) > box.x0 && cx(it) < box.x1 && (it.top + it.bot) / 2 > box.y0 && (it.top + it.bot) / 2 < box.y1);
      cells.push({ r, c, cs, rs, box, items: its });
    }
    if (cells.filter(c => c.items.length).length < 2) return null;
    const table = {
      k: 'table', top: ys[0], bot: ys[R], x0: xs[0], x1: xs[K],
      cols: xs.slice(1).map((x, i) => x - xs[i]),
      rows: Array.from({ length: R }, (_, r) => cells.filter(c => c.r === r).map(c => {
        const lines = groupLines(c.items);
        const mid = (c.box.x0 + c.box.x1) / 2;
        return {
          cs: c.cs, rs: c.rs,
          paras: lines.map(l => ({ tokens: l.tokens, center: Math.abs(cx(l) - mid) < 0.15 * (c.box.x1 - c.box.x0) && (l.x0 - c.box.x0) > 0.6 * l.fs }))
        };
      }))
    };
    return { table, inside };
  }

  function isFrame(C, items) {
    const near = 9, inside = items.filter(it => cx(it) > C.x0 && cx(it) < C.x1 && (it.top + it.bot) / 2 > C.y0 && (it.top + it.bot) / 2 < C.y1);
    const chars = inside.reduce((s, it) => s + (it.k === 't' ? it.s.length : 3), 0);
    if (chars < 20) return false;
    return C.shapes.every(s => {
      if (s.k === 'img') return false;
      const w = s.x1 - s.x0, h = s.y1 - s.y0;
      if (w > 14 && h > 14) return false;
      return s.x0 - C.x0 < near || C.x1 - s.x1 < near || s.y0 - C.y0 < near || C.y1 - s.y1 < near;
    });
  }

  /* ---------- ảnh từ trang ---------- */
  async function renderPage(page, scale) {
    const vp = page.getViewport({ scale });
    const c = document.createElement('canvas');
    c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return { canvas: c, scale };
  }
  function toPng(canvas) {
    return new Promise(ok => canvas.toBlob(b => b.arrayBuffer().then(a => ok({ data: new Uint8Array(a), url: URL.createObjectURL(b) })), 'image/png'));
  }
  async function crop(R, box, pad) {
    const s = R.scale, p = pad == null ? 2 : pad;
    const x = Math.max(0, Math.floor((box.x0 - p) * s)), y = Math.max(0, Math.floor((box.y0 - p) * s));
    const w = Math.min(R.canvas.width - x, Math.ceil((box.x1 - box.x0 + 2 * p) * s)), h = Math.min(R.canvas.height - y, Math.ceil((box.y1 - box.y0 + 2 * p) * s));
    if (w < 2 || h < 2) return null;
    const c = document.createElement('canvas'); c.width = w; c.height = h;
    c.getContext('2d').drawImage(R.canvas, x, y, w, h, 0, 0, w, h);
    const png = await toPng(c);
    return Object.assign(png, { wPt: w / s, hPt: h / s, x0: x / s });
  }

  /* ---------- đoạn văn ---------- */
  const MARK = /^\s*(Câu|Bài|Phần|PHẦN|Ví dụ|VÍ DỤ|Chú ý|Lưu ý|Nhận xét|Lời giải|Giải|Hướng dẫn|Đáp án|Định lí|Định lý|Định nghĩa|Tính chất|Hệ quả|[a-zđ]\)|[A-D]\.|[IVX]+\.|\d+[.)]\s|[-–•+*●○■□►])/;
  function plain(tokens) { return tokens.map(t => t.k === 't' ? t.s : ' ').join(''); }

  function buildParas(lines, Lm, Rm) {
    const out = []; let cur = null, prev = null;
    for (const ln of lines) {
      if (ln.block) { out.push(ln.block); cur = null; prev = null; continue; }
      const f = ln.fs, text = plain(ln.tokens);
      const hasTab = ln.tokens.some(t => t.k === 'tab');
      const center = Math.abs((ln.x0 - Lm) - (Rm - ln.x1)) < 2 * f && (ln.x0 - Lm) > 2.5 * f;
      let brk = !cur || center || cur.center || hasTab || cur.tab;
      if (!brk) {
        const gap = ln.top - prev.bot;
        if (gap > 0.9 * f) brk = true;
        else if (prev.x1 < Rm - 4 * f) brk = true;
        else if (MARK.test(text)) brk = true;
        else if (ln.x0 - prev.x0 > 1.2 * f && cur.lines.length > 1) brk = true;
      }
      if (brk) { cur = { k: 'p', lines: [], center, tab: hasTab }; out.push(cur); }
      cur.lines.push(ln); prev = ln;
    }
    for (const p of out) {
      if (p.k !== 'p') continue;
      const toks = [];
      p.lines.forEach((l, i) => {
        if (i) { const last = toks[toks.length - 1]; if (!(last && last.k === 't' && /\s$/.test(last.s))) toks.push({ k: 't', s: ' ', fs: l.fs }); }
        toks.push(...l.tokens);
      });
      p.tokens = toks;
      p.fs = median(p.lines.map(l => l.fs));
      const first = p.lines[0];
      const rest = p.lines.length > 1 ? Math.min(...p.lines.slice(1).map(l => l.x0)) : first.x0;
      p.indL = p.center ? 0 : Math.max(0, Math.min(first.x0, rest) - Lm);
      p.indFirst = p.center ? 0 : first.x0 - Math.min(first.x0, rest);
      p.tabs = toks.filter(t => t.k === 'tab' && t.x).map(t => Math.max(0, t.x - Lm));
      p.top = first.top;
      delete p.lines;
    }
    return out;
  }

  /* giữ nguyên từng dòng như bản gốc */
  function buildLineParas(seq, Lm, Rm) {
    const out = []; let prevBase = null, prevBot = null, prevFs = null;
    for (const ln of seq) {
      if (ln.block) {
        const b = ln.block;
        b.before = prevBot != null && b.top != null ? Math.max(0, b.top - prevBot) : 0;
        out.push(b); prevBot = b.bot != null ? b.bot : prevBot; prevBase = null; continue;
      }
      const f = ln.fs;
      const center = Math.abs((ln.x0 - Lm) - (Rm - ln.x1)) < 2 * f && (ln.x0 - Lm) > 2.5 * f;
      const right = !center && Math.abs(Rm - ln.x1) < 1.5 * f && (ln.x0 - Lm) > (Rm - Lm) * 0.45;
      const tall = (ln.bot - ln.top) > 1.6 * f;
      const h = f * 1.15;
      let before = 0;
      if (prevBase != null) before = Math.max(0, (ln.base - prevBase) - (tall ? (ln.bot - ln.top) : h)) * 0.92;
      else if (prevBot != null) before = Math.max(0, ln.top - prevBot) * 0.92;
      out.push({
        k: 'p', tokens: ln.tokens, center, right, fs: f,
        indL: center || right ? 0 : Math.max(0, ln.x0 - Lm), indFirst: 0,
        tabs: ln.tokens.filter(t => t.k === 'tab' && t.x).map(t => Math.max(0, t.x - Lm)),
        before, lineAtLeast: h, top: ln.top
      });
      prevBase = ln.base; prevBot = ln.bot; prevFs = f;
    }
    return out;
  }

  /* ---------- OCR (trang scan) ---------- */
  let ocrWorker = null;
  async function getOcr(onMsg) {
    if (ocrWorker) return ocrWorker;
    await loadScript(LIB.tess);
    const vieUrl = new URL(LIB.vie, location.href).href;
    const code = 'importScripts(' + JSON.stringify(vieUrl) + ');' +
      'var _f=self.fetch.bind(self);self.fetch=function(u,o){if(String(u).indexOf("vie.traineddata")>=0){var b=atob(self.OCR_VIE_B64),a=new Uint8Array(b.length);for(var i=0;i<b.length;i++)a[i]=b.charCodeAt(i);return Promise.resolve(new Response(a));}return _f(u,o);};' +
      'importScripts(' + JSON.stringify(LIB.tessWorker) + ');';
    const wurl = URL.createObjectURL(new Blob([code], { type: 'text/javascript' }));
    ocrWorker = await Tesseract.createWorker('vie', 1, {
      workerPath: wurl, workerBlobURL: false, corePath: LIB.tessCore, langPath: 'https://ocr.local/lang', cacheMethod: 'none',
      logger: m => { if (onMsg && m.status === 'recognizing text') onMsg(m.progress); }
    });
    return ocrWorker;
  }

  async function ocrPage(page, opt, onMsg, bodyFs) {
    const R = await renderPage(page, 3);
    const w = await getOcr(onMsg);
    const { data } = await w.recognize(R.canvas);
    const blocks = [];
    const paras = (data.paragraphs || []).slice().sort((a, b) => a.bbox.y0 - b.bbox.y0);
    const allLines = paras.flatMap(p => p.lines || []);
    const medH = median(allLines.map(l => l.bbox.y1 - l.bbox.y0)) || 30;
    const maxW = Math.max(1, ...allLines.map(l => l.bbox.x1 - l.bbox.x0));
    const left = Math.min(...allLines.map(l => l.bbox.x0));
    let cur = null, prevLn = null;
    for (const p of paras) {
      cur = null;
      for (const ln of p.lines || []) {
        const t = (ln.text || '').replace(/\s+/g, ' ').trim();
        if (!t) continue;
        const h = ln.bbox.y1 - ln.bbox.y0;
        const good = ln.confidence >= 62 && /[A-Za-zÀ-ỹ]{2}/.test(t) && h <= 1.45 * medH;
        if (!good) {
          cur = null;
          const b = ln.bbox, s = R.scale;
          const img = await crop(R, { x0: b.x0 / s, y0: b.y0 / s, x1: b.x1 / s, y1: b.y1 / s }, 3);
          if (img) blocks.push({ k: 'img', img, x0: b.x0 / s, x1: b.x1 / s });
          prevLn = null; continue;
        }
        const newPara = !cur || MARK.test(t) || !prevLn || (prevLn.bbox.x1 - prevLn.bbox.x0) < 0.8 * maxW;
        if (newPara) {
          cur = { k: 'p', tokens: [{ k: 't', s: t, fs: bodyFs }], indL: 0, indFirst: Math.max(0, (ln.bbox.x0 - left) / R.scale), tabs: [], fs: bodyFs };
          if (cur.indFirst < 6) cur.indFirst = 0;
          blocks.push(cur);
        } else cur.tokens[0].s += ' ' + t;
        prevLn = ln;
      }
    }
    if (opt.ocrKeepImage) {
      const img = await crop(R, { x0: 0, y0: 0, x1: R.canvas.width / R.scale, y1: R.canvas.height / R.scale }, 0);
      if (img) blocks.push({ k: 'img', img, page: true });
    }
    return blocks;
  }

  /* ---------- xử lý một trang ---------- */
  async function analyzePage(page, opt, stats, prog) {
    const vp = page.getViewport({ scale: 1 });
    const W = vp.width, H = vp.height;
    if (opt.mode === 'layout') {
      const R = await renderPage(page, 2);
      const img = await crop(R, { x0: 0, y0: 0, x1: W, y1: H }, 0);
      stats.img++;
      return { W, H, blocks: [{ k: 'img', img, page: true }], lines: [] };
    }
    const opList = await page.getOperatorList();
    let items = await getTextItems(page, vp);
    const gr = getGraphics(opList, vp);
    const chars = items.reduce((s, it) => s + it.s.trim().length, 0);
    const fullImg = gr.some(g => g.k === 'img' && g.full);
    if (chars < 15 && (fullImg || gr.some(g => g.k === 'img'))) {
      stats.scan++;
      if (opt.ocr) {
        prog('Đang nhận dạng chữ (OCR)…');
        try {
          const blocks = await ocrPage(page, opt, p => prog('Đang nhận dạng chữ (OCR) ' + Math.round(p * 100) + '%'), null);
          stats.ocr++;
          return { W, H, blocks, lines: [], direct: true };
        } catch (e) { stats.ocrFail = (stats.ocrFail || 0) + 1; /* không chạy được OCR: giữ ảnh trang */ }
      }
      const R = await renderPage(page, 2);
      const img = await crop(R, { x0: 0, y0: 0, x1: W, y1: H }, 0);
      stats.img++;
      return { W, H, blocks: [{ k: 'img', img, page: true }], lines: [] };
    }
    items = detectMath(items, gr, stats);
    const medFs = median(items.filter(i => i.k === 't').map(i => i.fs)) || 12;

    let R = null;
    const need = async () => R || (R = await renderPage(page, Math.min(3, 2600 / Math.max(W, H))));
    const blocks = [];
    const clusters = clusterGraphics(gr.filter(g => !g.full), 2.5).sort((a, b) => a.y0 - b.y0);
    for (const C of clusters) {
      const area = (C.x1 - C.x0) * (C.y1 - C.y0);
      const onlyThinLine = C.shapes.every(s => s.k === 'h' || s.k === 'v') && ((C.y1 - C.y0) < 3 || (C.x1 - C.x0) < 3);
      if (onlyThinLine) continue;           // đường kẻ trang trí
      const T = tryTable(C, items);
      if (T && T.frame) continue;           // khung viền quanh chữ: giữ chữ
      if (T) {
        items = items.filter(it => T.inside.indexOf(it) < 0);
        blocks.push(T.table); stats.table++;
        continue;
      }
      if (isFrame(C, items)) continue;
      if (area < 4) continue;
      // hình vẽ: kéo theo nhãn chữ quanh hình
      const box = { x0: C.x0, y0: C.y0, x1: C.x1, y1: C.y1 };
      let grabbed = [];
      for (let pass = 0; pass < 2; pass++) {
        for (const it of items) {
          if (grabbed.indexOf(it) >= 0) continue;
          const inBox = cx(it) >= box.x0 && cx(it) <= box.x1 && (it.top + it.bot) / 2 >= box.y0 && (it.top + it.bot) / 2 <= box.y1;
          const short = it.k === 't' && it.s.trim().length <= 4;
          const d = Math.max(box.x0 - it.x1, it.x0 - box.x1, box.y0 - it.bot, it.top - box.y1, 0);
          if (inBox || (short && d < 1.1 * it.fs)) {
            grabbed.push(it);
            box.x0 = Math.min(box.x0, it.x0); box.x1 = Math.max(box.x1, it.x1); box.y0 = Math.min(box.y0, it.top); box.y1 = Math.max(box.y1, it.bot);
          }
        }
      }
      const inlineSize = (box.y1 - box.y0) < 2.2 * medFs && (box.x1 - box.x0) < 12 * medFs;
      // nếu hình "nuốt" cả đoạn chữ dài thì không phải hình minh hoạ
      const grabbedChars = grabbed.reduce((s, it) => s + (it.k === 't' ? it.s.length : 0), 0);
      if (!inlineSize && grabbedChars > 160) continue;
      await need();
      const img = await crop(R, box, 2);
      if (!img) continue;
      items = items.filter(it => grabbed.indexOf(it) < 0);
      stats.img++;
      if (inlineSize) items.push({ k: 'img', img, x0: box.x0, x1: box.x1, top: box.y0, bot: box.y1, base: box.y1 - 0.2 * medFs, fs: medFs });
      else blocks.push({ k: 'img', img, top: box.y0, bot: box.y1, x0: box.x0, x1: box.x1 });
    }
    const lines = groupLines(items);
    return { W, H, lines, blocks };
  }

  /* ---------- toàn bộ tài liệu ---------- */
  async function analyze(buf, opt, onProg) {
    await ready();
    const prog = onProg || (() => { });
    const pdf = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
    const N = Math.min(pdf.numPages, opt.maxPages || pdf.numPages);
    const stats = { pages: N, total: pdf.numPages, frac: 0, rad: 0, img: 0, table: 0, scan: 0, ocr: 0 };
    const pages = [];
    for (let p = 1; p <= N; p++) {
      prog('Đang đọc trang ' + p + '/' + N, (p - 1) / N, p);
      const page = await pdf.getPage(p);
      const r = await analyzePage(page, opt, stats, m => prog(m + ' – trang ' + p + '/' + N, (p - 0.5) / N, p));
      pages.push(r);
      page.cleanup();
    }
    // lề chung
    const allLines = pages.flatMap(p => p.lines);
    const W = pages[0] ? pages[0].W : 595, H = pages[0] ? pages[0].H : 842;
    const xs0 = allLines.map(l => l.x0).sort((a, b) => a - b), xs1 = allLines.map(l => l.x1).sort((a, b) => a - b);
    const Lm = xs0.length ? xs0[Math.floor(xs0.length * 0.05)] : 56;
    const Rm = xs1.length ? xs1[Math.floor(xs1.length * 0.95)] : W - 56;
    const tops = pages.map(p => p.lines.length ? Math.min(...p.lines.map(l => l.top)) : null).filter(v => v != null);
    const topM = tops.length ? Math.min(...tops) - 2 : 42;
    const bodyFs = median(allLines.flatMap(l => l.items.filter(i => i.k === 't').map(i => i.fs))) || 13;
    for (const pg of pages) {
      if (pg.direct) { pg.paras = pg.blocks; continue; }
      const seq = pg.lines.map(l => l).concat(pg.blocks.filter(b => b.k !== 'p').map(b => ({ block: b, top: b.top == null ? -1 : b.top })));
      seq.sort((a, b) => (a.top) - (b.top));
      pg.paras = opt.mode === 'lines' ? buildLineParas(seq, Lm, Rm) : buildParas(seq, Lm, Rm);
      pg.paras.forEach(b => { if (b.k === 'p') b.tokens.forEach(t => { if (t.k === 't' && t.fs == null) t.fs = bodyFs; }); });
    }
    pages.forEach(pg => (pg.paras || []).forEach(b => { if (b.k === 'p' && b.fs == null) b.fs = bodyFs; }));
    pdf.destroy();
    return { pages, stats, W, H, Lm, Rm, bodyFs, topM };
  }

  /* ---------- tạo file Word ---------- */
  function buildDocx(res, opt) {
    const D = window.docx;
    const font = opt.font || 'Times New Roman';
    const sz = fs => {
      const f = fs || res.bodyFs;
      return Math.max(8, Math.round(opt.size ? opt.size * 2 * f / res.bodyFs : f * 2));
    };
    const tw = pt => Math.round(pt * 20);
    const mL = Math.min(Math.max(res.Lm, 28), 113), mR = Math.min(Math.max(res.W - res.Rm, 28), 113);
    const contentW = res.W - mL - mR;
    const px = pt => Math.round(pt * 96 / 72);
    const imgRun = img => {
      let w = img.wPt, h = img.hPt;
      if (w > contentW) { h = h * contentW / w; w = contentW; }
      return new D.ImageRun({ data: img.data, transformation: { width: px(w), height: px(h) } });
    };

    function mathNodes(tokens) {
      const nodes = [];
      for (const t of tokens) {
        if (t.k === 't') {
          const s = t.s.replace(/\t/g, ' ');
          if (t.sup || t.sub) {
            let base;
            const last = nodes[nodes.length - 1];
            if (last && last.k === 'r' && last.s.trim().length) { const tr = last.s.replace(/\s+$/, ''); base = { k: 'r', s: tr.slice(-1) }; last.s = tr.slice(0, -1); if (!last.s) nodes.pop(); }
            else if (last && last.k !== 'r') base = nodes.pop();
            else base = { k: 'r', s: '' };
            nodes.push({ k: t.sup ? 'sup' : 'sub', base, s: s.trim() });
          } else {
            const last = nodes[nodes.length - 1];
            if (last && last.k === 'r') last.s += s; else nodes.push({ k: 'r', s });
          }
        } else if (t.k === 'frac') nodes.push({ k: 'frac', num: t.num, den: t.den });
        else if (t.k === 'rad') nodes.push({ k: 'rad', body: t.body });
      }
      return nodes.map(n => {
        if (n.k === 'r') return new D.MathRun(n.s.replace(/\s+/g, ' ').trim() || ' ');
        if (n.k === 'frac') return new D.MathFraction({ numerator: mathNodes(n.num), denominator: mathNodes(n.den) });
        if (n.k === 'rad') return new D.MathRadical({ children: mathNodes(n.body) });
        const base = n.base.k === 'r' ? [new D.MathRun(n.base.s || ' ')] : mathNodes([n.base.k === 'frac' ? { k: 'frac', num: n.base.num, den: n.base.den } : { k: 'rad', body: n.base.body }]);
        return n.k === 'sup' ? new D.MathSuperScript({ children: base, superScript: [new D.MathRun(n.s)] })
          : new D.MathSubScript({ children: base, subScript: [new D.MathRun(n.s)] });
      });
    }

    function runs(tokens) {
      const out = [];
      for (const t of tokens) {
        if (t.k === 't') {
          const parts = t.s.split('\t');
          parts.forEach((s, i) => {
            if (i) out.push(new D.TextRun({ children: [new D.Tab()] }));
            if (s) out.push(new D.TextRun({ text: s, bold: t.b || undefined, italics: t.i || undefined, underline: t.u ? {} : undefined, superScript: t.sup || undefined, subScript: t.sub || undefined, size: sz(t.fs), font }));
          });
        } else if (t.k === 'tab') out.push(new D.TextRun({ children: [new D.Tab()] }));
        else if (t.k === 'frac' || t.k === 'rad') out.push(new D.Math({ children: mathNodes([t]) }));
        else if (t.k === 'img') out.push(imgRun(t.img));
      }
      return out;
    }

    const children = [];
    const lines = opt.mode === 'lines';
    res.pages.forEach((pg, pi) => {
      let firstOfPage = true;
      const brk = () => { const v = (opt.pageBreak || lines) && pi > 0 && firstOfPage; firstOfPage = false; return v || undefined; };
      for (const b of pg.paras || []) {
        if (b.k === 'p') {
          const ind = {};
          if (b.indL > 1) ind.left = tw(b.indL);
          if (b.lineAtLeast && !b.center) ind.right = -tw(Math.max(0, Math.min(mR - 6, 34)));
          if (b.indFirst > 1) ind.firstLine = tw(b.indFirst); else if (b.indFirst < -1) ind.hanging = tw(-b.indFirst);
          children.push(new D.Paragraph({
            children: runs(b.tokens),
            alignment: b.center ? D.AlignmentType.CENTER : b.right ? D.AlignmentType.RIGHT : undefined,
            indent: Object.keys(ind).length ? ind : undefined,
            tabStops: b.tabs && b.tabs.length ? b.tabs.map(x => ({ type: D.TabStopType.LEFT, position: tw(x) })) : undefined,
            spacing: b.lineAtLeast ? { before: tw(b.before || 0), after: 0, line: tw(b.lineAtLeast), lineRule: 'atLeast' } : { after: 60, line: 276 },
            pageBreakBefore: brk()
          }));
        } else if (b.k === 'img') {
          const centered = b.page || (b.x0 != null && Math.abs((b.x0 - res.Lm) - (res.Rm - b.x1)) < 20);
          children.push(new D.Paragraph({
            children: [imgRun(b.img)], alignment: centered ? D.AlignmentType.CENTER : undefined,
            indent: !centered && b.x0 > res.Lm + 2 ? { left: tw(b.x0 - res.Lm) } : undefined,
            spacing: lines ? { before: tw(b.before || 0), after: 0 } : { before: 60, after: 60 }, pageBreakBefore: brk()
          }));
        } else if (b.k === 'table') {
          if (brk()) children.push(new D.Paragraph({ children: [], pageBreakBefore: true }));
          else if (lines && b.before > 2) children.push(new D.Paragraph({ children: [], spacing: { before: 0, after: 0, line: tw(b.before), lineRule: 'exact' } }));
          const tot = b.cols.reduce((s, c) => s + c, 0);
          const scale = tot > contentW ? contentW / tot : 1;
          children.push(new D.Table({
            width: { size: tw(tot * scale), type: D.WidthType.DXA },
            columnWidths: b.cols.map(c => tw(c * scale)),
            rows: b.rows.map(row => new D.TableRow({
              children: row.map(cell => new D.TableCell({
                columnSpan: cell.cs > 1 ? cell.cs : undefined,
                rowSpan: cell.rs > 1 ? cell.rs : undefined,
                verticalAlign: D.VerticalAlign.CENTER,
                margins: { left: 80, right: 80, top: 30, bottom: 30 },
                children: cell.paras.length ? cell.paras.map(p => new D.Paragraph({ children: runs(p.tokens), alignment: p.center ? D.AlignmentType.CENTER : undefined }))
                  : [new D.Paragraph('')]
              }))
            }))
          }));
          children.push(new D.Paragraph({ children: [], spacing: { after: 60 } }));
        }
      }
    });
    if (!children.length) children.push(new D.Paragraph(''));
    const doc = new D.Document({
      creator: 'Chuyển PDF Toán sang Word',
      styles: { default: { document: { run: { font, size: sz(res.bodyFs) } } } },
      sections: [{
        properties: { page: { size: { width: tw(res.W), height: tw(res.H) }, margin: { left: tw(mL), right: tw(mR), top: tw(lines ? Math.min(Math.max(res.topM || 42, 20), 90) : 42), bottom: tw(lines ? 18 : 42) } } },
        children
      }]
    });
    return D.Packer.toBlob(doc);
  }

  /* ---------- xem trước ---------- */
  const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  function htmlTokens(tokens) {
    return tokens.map(t => {
      if (t.k === 't') {
        let h = esc(t.s).replace(/\t/g, '<span class="tb"></span>');
        if (t.b) h = '<b>' + h + '</b>'; if (t.i) h = '<i>' + h + '</i>'; if (t.u) h = '<u>' + h + '</u>';
        if (t.sup) h = '<sup>' + h + '</sup>'; if (t.sub) h = '<sub>' + h + '</sub>';
        return h;
      }
      if (t.k === 'tab') return '<span class="tb"></span>';
      if (t.k === 'frac') return '<span class="fr"><span>' + htmlTokens(t.num) + '</span><span>' + htmlTokens(t.den) + '</span></span>';
      if (t.k === 'rad') return '<span class="rd">√<span>' + htmlTokens(t.body) + '</span></span>';
      if (t.k === 'img') return '<img class="il" alt="" src="' + t.img.url + '">';
      return '';
    }).join('');
  }
  function preview(res, maxPages) {
    return res.pages.slice(0, maxPages || 5).map((pg, i) => '<section class="pv"><div class="pvh">Trang ' + (i + 1) + '</div>' +
      (pg.paras || []).map(b => {
        if (b.k === 'p') return '<p' + (b.center ? ' class="c"' : '') + (b.indL || b.indFirst ? ' style="padding-left:' + Math.round(b.indL) + 'px;text-indent:' + Math.round(b.indFirst) + 'px"' : '') + '>' + htmlTokens(b.tokens) + '</p>';
        if (b.k === 'img') return '<p class="c"><img alt="Hình" src="' + b.img.url + '" style="width:' + Math.round(Math.min(b.img.wPt, 520)) + 'px"></p>';
        if (b.k === 'table') return '<div class="scroll"><table class="tbl">' + b.rows.map(r => '<tr>' + r.map(c => '<td' + (c.cs > 1 ? ' colspan="' + c.cs + '"' : '') + (c.rs > 1 ? ' rowspan="' + c.rs + '"' : '') + '>' + c.paras.map(p => htmlTokens(p.tokens)).join('<br>') + '</td>').join('') + '</tr>').join('') + '</table></div>';
        return '';
      }).join('') + '</section>').join('');
  }

  async function pageCount(buf) {
    await ready();
    const pdf = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
    const n = pdf.numPages; pdf.destroy(); return n;
  }

  window.PdfWord = { ready, analyze, buildDocx, preview, pageCount, loadScript, LIB, _dbg: { getTextItems, getGraphics, detectMath } };
})();
