// Word -> PDF sin internet: dibuja el .docx en la página (oculto), mide dónde cayó cada palabra
// y la escribe como texto real en un PDF.
import { Aviso, libPDF, libZip, script, lienzo, aBlob, respiro } from './util.js';

const PAG = '\uE001', TOT = '\uE002', K = 72 / 96;
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

// Detalles que el dibujante no resuelve solo: estilo por defecto, colores del tema y filas con formato
async function completar(zip) {
  const de = (n, t) => [...n.children].find(c => c.localName === t), at = (n, a) => n?.getAttributeNS(W, a);
  const nuevo = (d, t, v) => { const n = d.createElementNS(W, 'w:' + t); n.setAttributeNS(W, 'w:val', v); return n; };
  let normal = null;
  for (const f of [...zip.file(/word\/styles\.xml$/), ...zip.file(/word\/(document|footnotes|endnotes|header[^/]*|footer[^/]*)\.xml$/)]) {
    const d = new DOMParser().parseFromString(await f.async('string'), 'application/xml'), todos = t => [...d.getElementsByTagNameNS(W, t)];
    if (f.name.endsWith('styles.xml')) normal = at(todos('style').find(s => at(s, 'type') === 'paragraph' && /^(1|true)$/.test(at(s, 'default') || '')), 'styleId');
    for (const c of [...todos('color'), ...todos('shd')]) { if (at(c, 'val') && at(c, 'val') !== 'auto') c.removeAttributeNS(W, 'themeColor'); if (at(c, 'fill') && at(c, 'fill') !== 'auto') c.removeAttributeNS(W, 'themeFill'); }
    todos('link').forEach(l => l.remove()); // el estilo vinculado taparía el color del título
    if (!f.name.endsWith('styles.xml')) {
      if (normal) for (const p of todos('p')) { let pp = de(p, 'pPr'); if (!pp) { pp = d.createElementNS(W, 'w:pPr'); p.prepend(pp); } if (!de(pp, 'pStyle')) pp.prepend(nuevo(d, 'pStyle', normal)); }
      for (const t of todos('tbl')) {
        const look = de(de(t, 'tblPr') || t, 'tblLook'), hex = parseInt(at(look, 'val') || '0', 16), si = (a, bit) => at(look, a) != null ? /^(1|true)$/.test(at(look, a)) : !!(hex & bit);
        const pf = si('firstRow', 0x20), uf = si('lastRow', 0x40), pc = si('firstColumn', 0x80), uc = si('lastColumn', 0x100), fs = [...t.children].filter(x => x.localName === 'tr');
        const marcar = (n, pr, bits) => { let q = de(n, pr); if (!q) { q = d.createElementNS(W, 'w:' + pr); n.prepend(q); } if (!de(q, 'cnfStyle')) q.prepend(nuevo(d, 'cnfStyle', bits.map(Number).join('').padEnd(12, '0'))); };
        fs.forEach((tr, i) => {
          const a = pf && i === 0, b = uf && i === fs.length - 1, k = i - (pf ? 1 : 0), banda = !a && !b && !si('noHBand', 0x200);
          marcar(tr, 'trPr', [a, b, 0, 0, 0, 0, banda && k % 2 === 0, banda && k % 2 === 1]);
          const cs = [...tr.children].filter(x => x.localName === 'tc');
          cs.forEach((tc, j) => marcar(tc, 'tcPr', [0, 0, pc && j === 0, uc && j === cs.length - 1]));
        });
      }
    }
    zip.file(f.name, new XMLSerializer().serializeToString(d));
  }
}

// En encabezados y pies, cambia el número de página guardado por una señal que se rellena al final
async function prepararZip(file) {
  const Z = await libZip(); let zip;
  try { zip = await Z.loadAsync(await file.arrayBuffer()); } catch { throw new Aviso(`«${file.name}» no es un Word .docx válido, o tiene contraseña.`); }
  if (!zip.file('[Content_Types].xml')) throw new Aviso(`«${file.name}» no es un Word .docx válido.`);
  for (const f of zip.file(/word\/(header|footer)[^/]*\.xml$/)) {
    const d = new DOMParser().parseFromString(await f.async('string'), 'application/xml');
    const señal = s => /^\s*PAGE\b/i.test(s) ? PAG : /^\s*(NUMPAGES|SECTIONPAGES)\b/i.test(s) ? TOT : null;
    const poner = (ts, s) => ts.forEach((t, i) => t.textContent = i ? '' : s);
    for (const s of d.getElementsByTagNameNS(W, 'fldSimple')) { const x = señal(s.getAttributeNS(W, 'instr') || ''); if (x) poner([...s.getElementsByTagNameNS(W, 't')], x); }
    let inst = '', fase = 0, ts = [];
    for (const e of [...d.getElementsByTagNameNS(W, '*')]) {
      if (e.localName === 'fldChar') {
        const t = e.getAttributeNS(W, 'fldCharType');
        if (t === 'begin') { inst = ''; fase = 1; ts = []; }
        else if (t === 'separate') fase = 2;
        else { const x = señal(inst); if (x && fase) { if (!ts.length) { const n = d.createElementNS(W, 'w:t'); e.parentNode.insertBefore(n, e); ts = [n]; } poner(ts, x); } fase = 0; }
      } else if (e.localName === 'instrText' && fase === 1) inst += e.textContent;
      else if (e.localName === 't' && fase === 2) ts.push(e);
    }
    zip.file(f.name, new XMLSerializer().serializeToString(d));
  }
  await completar(zip);
  return zip.generateAsync({ type: 'blob' });
}

const romano = n => [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']].reduce((s, [v, r]) => { while (n >= v) { s += r; n -= v; } return s; }, '');
const letra = n => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + n % 26) + s; n = Math.floor(n / 26); } return s; };
const numero = (n, f) => /alpha|latin/.test(f) ? (f.startsWith('upper') ? letra(n).toUpperCase() : letra(n)) : /roman/.test(f) ? (f.startsWith('upper') ? romano(n).toUpperCase() : romano(n)) : f === 'decimal-leading-zero' ? String(n).padStart(2, '0') : f === 'none' ? '' : String(n);
const VIÑETA = { '\uF0B7': '•', '\uF0A7': '▪', '\uF0D8': '➢', '\uF0FC': '✓', '\uF0A8': '□', '\uF076': '❖', '\uF06F': '□', '\uF0E0': '→' };

// Las viñetas y números de lista son «::before» y no se pueden medir: se cambian por texto real
function listas(raiz) {
  const cont = {}, leer = s => { const m = s?.match(/([\w-]+)\s+(-?\d+)/g) || []; for (const p of m) { const [k, v] = p.split(/\s+/); cont[k] = +v; } };
  leer(getComputedStyle(raiz.querySelector('.docx-wrapper') || raiz).counterReset);
  const datos = [];
  for (const p of raiz.querySelectorAll('p[class*="docx-num-"]')) {
    const cs = getComputedStyle(p), b = getComputedStyle(p, '::before');
    leer(cs.counterSet);
    const inc = b.counterIncrement?.match(/([\w-]+)\s+(\d+)/); if (inc) cont[inc[1]] = (cont[inc[1]] || 0) + +inc[2];
    if (!b.content || b.content === 'none' || b.content === 'normal') continue;
    let t = '';
    for (const m of b.content.matchAll(/counter\(\s*([\w-]+)\s*(?:,\s*([\w-]+)\s*)?\)|"((?:[^"\\]|\\.)*)"/g)) t += m[1] ? numero(cont[m[1]] || 0, m[2] || 'decimal') : m[3].replace(/\\9\s?/g, '\t').replace(/\\a0\s?/gi, '\u00a0').replace(/\\(.)/g, '$1');
    const tab = t.includes('\t');
    t = t.replace(/\t/g, '').replace(/[\uF000-\uF0FF]/g, c => VIÑETA[c] || '•');
    datos.push([p, t, tab, Math.max(0, -parseFloat(cs.textIndent) || 0), { font: b.font, color: b.color }]);
  }
  for (const [p, t, tab, sangria, st] of datos) {
    const s = document.createElement('span');
    s.textContent = t;
    s.style.cssText = `display:inline-block;white-space:pre;text-indent:0;${tab ? `min-width:${sangria || 24}px;padding-right:${sangria ? 0 : 4}px;` : ''}`;
    s.style.font = st.font; s.style.color = st.color;
    if (/symbol|wingdings/i.test(s.style.fontFamily)) s.style.fontFamily = 'Arial, sans-serif';
    p.classList.add('sin-marca'); p.style.listStyleType = 'none'; p.prepend(s);
  }
}

const rgbDe = s => { const m = s.match(/[\d.]+/g)?.map(Number); return !m || m[3] === 0 ? null : [m[0] / 255, m[1] / 255, m[2] / 255]; };

export async function wordAPdf(file) {
  const L = await libPDF();
  await libZip(); await script('docx-preview.min.js');
  const datos = await prepararZip(file);
  const host = document.createElement('div');
  host.style.cssText = 'all:initial;position:absolute;left:-30000px;top:0;width:3000px;pointer-events:none';
  host.setAttribute('aria-hidden', 'true');
  const sh = host.attachShadow({ mode: 'open' }), est = document.createElement('div'), cuerpo = document.createElement('div');
  sh.append(est, cuerpo); document.body.append(host);
  try {
    try { await window.docx.renderAsync(datos, cuerpo, est, { inWrapper: true, experimental: true, renderAltChunks: false, ignoreLastRenderedPageBreak: true, useBase64URL: true }); }
    catch (e) { console.error(e); throw new Aviso(`No se pudo leer «${file.name}». Ábrelo en Word y guárdalo de nuevo como .docx.`); }
    const st = document.createElement('style');
    st.textContent = '.sin-marca::before{content:none!important}.docx-wrapper{display:block!important;padding:0!important;background:none!important}.docx-wrapper>section.docx{margin:0!important;box-shadow:none!important}.docx{hyphens:manual!important}';
    est.append(st);
    listas(cuerpo);
    for (const l of cuerpo.querySelectorAll('section.docx ol')) [...l.children].forEach((li, i) => { const s = document.createElement('span'); s.textContent = `${(l.start || 1) + i}. `; (li.querySelector('p') || li).prepend(s); });
    await Promise.all([...cuerpo.querySelectorAll('img')].map(i => i.decode().catch(() => {})));
    await new Promise(r => setTimeout(r, 750)); // los tabuladores se calculan medio segundo después
    return await escribir(L, cuerpo);
  } finally { host.remove(); }
}

const medidor = document.createElement('canvas').getContext('2d');

// Recoge texto, imágenes, fondos y bordes de una zona, en px relativos a (x0,y0)
function recoger(zona, x0, y0) {
  const flujo = [], deco = []; let fila = null;
  const caja = (n, cs) => {
    const r = n.getBoundingClientRect(); if (!r.width && !r.height) return;
    const x = r.left - x0, y = r.top - y0, bg = rgbDe(cs.backgroundColor);
    if (bg && cs.display === 'inline') for (const q of n.getClientRects()) deco.push({ x: q.left - x0, y: q.top - y0, w: q.width, h: q.height, c: bg });
    else if (bg) deco.push({ x, y, w: r.width, h: r.height, c: bg });
    if (cs.display === 'inline') return;
    for (const [l, bx, by, bw, bh] of [['Top', 0, 0, 1, 0], ['Bottom', 0, 1, 1, 0], ['Left', 0, 0, 0, 1], ['Right', 1, 0, 0, 1]]) {
      const g = parseFloat(cs[`border${l}Width`]), c = rgbDe(cs[`border${l}Color`]);
      if (!g || !c || cs[`border${l}Style`] === 'none' || cs[`border${l}Style`] === 'hidden') continue;
      deco.push(bw ? { x, y: y + by * (r.height - g), w: r.width, h: g, c, linea: 1 } : { x: x + bx * (r.width - g), y, w: g, h: r.height, c, linea: 1 });
    }
  };
  const texto = (n, cs, raya) => {
    const s = n.data; if (!s.trim()) return;
    const col = rgbDe(cs.color); if (!col) return;
    const rg = document.createRange(), tam = parseFloat(cs.fontSize);
    const base = { tam, col, peso: +cs.fontWeight >= 600, cur: /italic|oblique/.test(cs.fontStyle), fam: cs.fontFamily, raya, font: `${cs.fontStyle} ${cs.fontWeight} ${tam}px ${cs.fontFamily}` };
    medidor.font = base.font;
    const m = medidor.measureText('Hg'), asc = m.fontBoundingBoxAscent / (m.fontBoundingBoxAscent + m.fontBoundingBoxDescent) || .8;
    const añadir = (a, b) => {
      rg.setStart(n, a); rg.setEnd(n, b);
      const rs = [...rg.getClientRects()].filter(r => r.width > 0);
      if (!rs.length) return;
      if (rs.length > 1 && b - a > 1) { for (let i = a; i < b; i++) añadir(i, i + 1); return; }
      const r = rs[0]; let t = s.slice(a, b);
      if (cs.textTransform === 'uppercase') t = t.toUpperCase(); else if (cs.textTransform === 'lowercase') t = t.toLowerCase();
      flujo.push({ ...base, fila, t, x: r.left - x0, y: r.top - y0, w: r.width, h: r.height, asc: r.height * asc, esp: /\s/.test(s[b] || '') });
    };
    for (const p of s.matchAll(/\S+/g)) añadir(p.index, p.index + p[0].length);
  };
  const andar = (n, raya) => {
    if (n.nodeType === 3) { const cs = getComputedStyle(n.parentElement); if (cs.visibility !== 'hidden') texto(n, cs, raya); return; }
    if (n.nodeType !== 1 || /^(style|script|iframe)$/i.test(n.tagName)) return;
    const cs = getComputedStyle(n); if (cs.display === 'none') return;
    if (n.tagName === 'IMG') { const r = n.getBoundingClientRect(); if (n.naturalWidth && r.width) flujo.push({ fila, img: n, x: r.left - x0, y: r.top - y0, w: r.width, h: r.height }); return; }
    if (n.namespaceURI.endsWith('svg')) { for (const c of n.childNodes) andar(c, raya); return; }
    caja(n, cs);
    const l = cs.textDecorationLine || '', nueva = { sub: raya.sub || l.includes('underline'), tac: raya.tac || l.includes('line-through') };
    const antes = fila;
    if (n.tagName === 'TR' && fila == null) { const q = n.getBoundingClientRect(); if (q.height < 400) fila = q.top - y0; } // una fila no se parte entre dos hojas
    for (const c of n.childNodes) andar(c, nueva);
    fila = antes;
  };
  andar(zona, {});
  return { flujo, deco };
}

async function escribir(L, cuerpo) {
  const { PDFDocument, StandardFonts: F, rgb } = L, doc = await PDFDocument.create(), fuentes = {}, imgs = new Map(), hojas = [];
  const fuente = async i => {
    const g = /courier|consol|mono|menlo/i.test(i.fam.split(',')[0]) ? 'Courier' : /times|georgia|cambria|garamond|book|roman|palatino|liberation serif|^"?serif/i.test(i.fam.split(',')[0]) ? 'Times' : 'Helvetica';
    const v = (i.peso ? 'Bold' : '') + (i.cur ? (g === 'Times' ? 'Italic' : 'Oblique') : ''), k = g + v;
    return fuentes[k] ||= await doc.embedFont(F[g === 'Times' ? 'TimesRoman' + v : k]);
  };
  const dibTexto = async (h, i, dy, ctx) => {
    let t = i.t.replace(PAG, ctx.p).replace(TOT, ctx.n); const señal = t !== i.t, f = await fuente(i), s = i.tam * K;
    const x = i.x * K, y = h.alto - (i.y + dy + i.asc) * K;
    let cod; try { cod = f.encodeText(t + (i.esp ? ' ' : '')); } catch { /* símbolo o emoji */ }
    if (cod) {
      const w = f.widthOfTextAtSize(t, s), k = señal ? 100 : Math.max(50, Math.min(160, i.w * K / w * 100));
      const nom = (h.fs ||= new Map()).get(f) || h.pg.node.newFontDictionary(f.name, f.ref); h.fs.set(f, nom);
      h.pg.pushOperators(L.pushGraphicsState(), L.beginText(), L.setFillingRgbColor(...i.col), L.setFontAndSize(nom, s), L.setCharacterSqueeze(k), L.setTextMatrix(1, 0, 0, 1, x, y), L.showText(cod), L.endText(), L.popGraphicsState());
    } else {
      const e = 4, [c, g] = lienzo(i.w * e + 4, i.h * e);
      g.scale(e, e); g.font = i.font; g.fillStyle = `rgb(${i.col.map(v => v * 255)})`; g.fillText(t, 0, i.asc);
      const im = await doc.embedPng(await (await aBlob(c, 'image/png')).arrayBuffer());
      h.pg.drawImage(im, { x, y: h.alto - (i.y + dy + i.h) * K, width: c.width / e * K, height: i.h * K });
    }
    const w = (i.esp && i.raya.sub ? i.w + i.tam * .28 : i.w) * K;
    if (i.raya.sub) h.pg.drawRectangle({ x, y: y - s * .13, width: w, height: s * .055, color: rgb(...i.col) });
    if (i.raya.tac) h.pg.drawRectangle({ x, y: y + s * .27, width: i.w * K, height: s * .055, color: rgb(...i.col) });
  };
  const dibImg = async (h, i, dy) => {
    let im = imgs.get(i.img.src);
    if (!im) {
      const b = Uint8Array.from(atob(i.img.src.split(',')[1] || ''), c => c.charCodeAt(0));
      try { im = b[0] === 0x89 ? await doc.embedPng(b) : b[0] === 0xFF ? await doc.embedJpg(b) : null; } catch { im = null; }
      if (!im) { const [c, g] = lienzo(i.img.naturalWidth, i.img.naturalHeight); g.drawImage(i.img, 0, 0); im = await doc.embedPng(await (await aBlob(c, 'image/png')).arrayBuffer()); }
      imgs.set(i.img.src, im);
    }
    h.pg.drawImage(im, { x: i.x * K, y: h.alto - (i.y + dy + i.h) * K, width: i.w * K, height: i.h * K });
  };
  // desde/hasta: franja visible en px, dy: corrimiento hacia la hoja
  const dibDeco = (h, z, desde, hasta, dy) => {
    for (const d of z.deco) {
      const a = Math.max(d.y, desde), b = Math.min(d.y + d.h, hasta); if (b <= a) continue;
      h.pg.drawRectangle({ x: d.x * K, y: h.alto - (b + dy) * K, width: Math.max(d.w * K, .3), height: Math.max((b - a) * K, .3), color: rgb(...d.c) });
    }
  };

  for (const sec of cuerpo.querySelectorAll('section.docx')) {
    const r = sec.getBoundingClientRect(), cs = getComputedStyle(sec), alto = parseFloat(cs.minHeight) || r.height, ancho = r.width;
    const enc = sec.querySelector(':scope>header'), pie = sec.querySelector(':scope>footer');
    const partes = [...sec.children].filter(n => n !== enc && n !== pie && !/style/i.test(n.tagName));
    const mt = parseFloat(cs.paddingTop), mb = parseFloat(cs.paddingBottom);
    const ze = enc && recoger(enc, r.left, r.top), zp = pie && recoger(pie, r.left, pie.getBoundingClientRect().bottom);
    const z = { flujo: [], deco: [] };
    for (const p of partes) { const q = recoger(p, r.left, r.top); z.flujo.push(...q.flujo); z.deco.push(...q.deco); }
    const y0 = partes.length ? partes[0].getBoundingClientRect().top - r.top : mt;
    const arriba = Math.max(mt, y0), pieAlto = pie ? pie.getBoundingClientRect().height : 0;
    // El pie suele subir sobre el margen (margen negativo): se respeta el mayor de los dos
    const piso = alto - Math.max(mb, pie ? Math.min(mb + pieAlto + parseFloat(getComputedStyle(pie).marginTop || 0), alto * .4) : 0);
    const util = Math.max(100, piso - arriba), orden = z.flujo.sort((a, b) => a.y - b.y);
    let desde = y0, dd = -1e6, i = 0, primera = true;
    while (primera || i < orden.length) {
      let corte = Infinity; const lim = desde + util + 1;
      for (let j = i; j < orden.length && orden[j].y <= lim; j++) if (orden[j].y + orden[j].h > lim && orden[j].y > desde + 1) { corte = orden[j].y; break; }
      if (corte === Infinity) { const s = orden.slice(i).find(o => o.y > lim); if (s) corte = s.y; }
      if (corte !== Infinity) { const f = orden.filter(o => o.y >= corte - 1 && o.y <= lim && o.fila != null && o.fila > desde + 1).map(o => o.fila); corte = Math.min(corte, ...f); }
      const h = { pg: doc.addPage([ancho * K, alto * K]), alto: alto * K, ze, zp, base: alto - (parseFloat(getComputedStyle(pie || sec).marginBottom) || 0) - mb };
      const dy = primera ? 0 : arriba - desde;
      // En la última hoja la franja llega hasta el final real del contenido
      // La raya de cierre de una tabla se queda con ella; la de inicio se va con la tabla
      const sig = orden.find(q => q.y >= corte - 1), hd = corte === Infinity ? 1e9 : corte + (sig?.fila != null ? -1 : 2);
      dibDeco(h, z, dd, hd, dy); dd = hd;
      for (; i < orden.length && orden[i].y < corte; i++) await (orden[i].img ? dibImg(h, orden[i], dy) : dibTexto(h, orden[i], dy, {}));
      hojas.push(h); desde = corte; primera = false;
      if (hojas.length % 5 === 0) await respiro();
    }
  }
  for (const [n, h] of hojas.entries()) for (const [z, dy] of [[h.ze, 0], [h.zp, h.base]]) if (z) {
    dibDeco(h, z, -1e6, 1e6, dy);
    for (const i of z.flujo) await (i.img ? dibImg(h, i, dy) : dibTexto(h, i, dy, { p: String(n + 1), n: String(hojas.length) }));
  }
  if (!hojas.length) doc.addPage();
  return doc.save();
}
