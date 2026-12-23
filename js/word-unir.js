// Une varios .docx en uno solo, trabajando sobre el XML interno de Word.
// El primer documento es la base. A lo que se agrega se le cambian los identificadores que
// chocarían (estilos, listas, notas, marcadores, imágenes) para que nada se sobreescriba.
import { Aviso, libZip, TIPOS, sinExt, respiro } from './util.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const CTW = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';

const leer = t => new DOMParser().parseFromString(t.replace(/^\uFEFF/, ''), 'application/xml');
const xml = d => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(d.documentElement);
const todos = (n, t) => [...n.getElementsByTagNameNS(W, t)];
const hijos = (n, t) => [...n.children].filter(c => c.namespaceURI === W && (!t || c.localName === t));
const hijo = (n, t) => n && hijos(n, t)[0];
const val = (n, a = 'val') => n?.getAttributeNS(W, a) ?? null;
const poner = (n, a, v) => n.setAttributeNS(W, 'w:' + a, v);
const nuevo = (d, t, at = {}) => { const n = d.createElementNS(W, 'w:' + t); for (const k in at) poner(n, k, at[k]); return n; };
const dir = p => p.slice(0, p.lastIndexOf('/') + 1);
const relsDe = p => `${dir(p)}_rels/${p.slice(p.lastIndexOf('/') + 1)}.rels`;
function resolver(desde, destino) {
  if (destino.startsWith('/')) return destino.slice(1);
  const s = [];
  for (const x of (dir(desde) + destino).split('/')) x === '..' ? s.pop() : x !== '.' && x && s.push(x);
  return s.join('/');
}

export class Paquete {
  static async abrir(file) {
    const p = new Paquete(), Z = await libZip();
    p.nombre = file.name;
    try { p.zip = await Z.loadAsync(await file.arrayBuffer()); }
    catch { throw new Aviso(`«${file.name}» no es un Word .docx válido, o tiene contraseña.`); }
    p.x = {};
    p.tipos = await p.doc('[Content_Types].xml');
    const raiz = await p.doc('_rels/.rels');
    const od = raiz && [...raiz.documentElement.children].find(r => r.getAttribute('Type').endsWith('/officeDocument'));
    if (!od) throw new Aviso(`«${file.name}» no es un Word .docx válido.`);
    p.main = resolver('', od.getAttribute('Target'));
    p.d = await p.doc(p.main);
    if (p.d?.documentElement.namespaceURI !== W) throw new Aviso(`«${file.name}» usa un formato de Word poco común (Strict). Ábrelo en Word y guárdalo como «Documento de Word (.docx)».`);
    p.rels = await p.relaciones(p.main);
    for (const k of ['styles', 'numbering', 'footnotes', 'endnotes', 'comments', 'theme', 'settings']) {
      p[k + 'Ruta'] = p.ruta(k);
      p[k] = p[k + 'Ruta'] && await p.doc(p[k + 'Ruta']);
    }
    return p;
  }
  async doc(r) {
    if (r in this.x) return this.x[r];
    const f = this.zip.file(r);
    if (!f) return null;
    const d = leer(await f.async('string'));
    if (d.getElementsByTagName('parsererror').length) throw new Aviso(`«${this.nombre}» está dañado por dentro.`);
    return this.x[r] = d;
  }
  async relaciones(parte) {
    const r = relsDe(parte);
    return await this.doc(r) || (this.x[r] = leer(`<Relationships xmlns="${PR}"/>`));
  }
  ruta(tipo) {
    const r = [...this.rels.documentElement.children].find(r => r.getAttribute('Type').endsWith('/' + tipo));
    return r && resolver(this.main, r.getAttribute('Target'));
  }
  tipoDe(ruta) {
    const c = [...this.tipos.documentElement.children];
    return c.find(o => o.localName === 'Override' && o.getAttribute('PartName').toLowerCase() === '/' + ruta.toLowerCase())?.getAttribute('ContentType')
      || c.find(o => o.localName === 'Default' && o.getAttribute('Extension').toLowerCase() === ruta.split('.').pop().toLowerCase())?.getAttribute('ContentType');
  }
  declarar(ruta, tipo) {
    if (!tipo || this.tipoDe(ruta) === tipo) return;
    const o = this.tipos.createElementNS(CT, 'Override');
    o.setAttribute('PartName', '/' + ruta); o.setAttribute('ContentType', tipo);
    this.tipos.documentElement.append(o);
  }
  relNueva(rels, tipo, destino, externo) {
    const usados = new Set([...rels.documentElement.children].map(r => r.getAttribute('Id')));
    let i = usados.size + 1; while (usados.has('rIdG' + i)) i++;
    const n = rels.createElementNS(PR, 'Relationship');
    n.setAttribute('Id', 'rIdG' + i); n.setAttribute('Type', tipo); n.setAttribute('Target', destino);
    if (externo) n.setAttribute('TargetMode', 'External');
    rels.documentElement.append(n);
    return 'rIdG' + i;
  }
  libre(ruta) {
    const m = ruta.match(/^(.*?)(\.[^.\/]+)?$/); let i = 1, r = ruta;
    while (this.zip.file(r) || r in this.x) r = `${m[1]}_g${i++}${m[2] || ''}`;
    return r;
  }
  async crearParte(tipo, raiz, ct) {
    const ruta = this.libre(`${dir(this.main)}${tipo}.xml`);
    this.x[ruta] = leer(`<w:${raiz} xmlns:w="${W}" xmlns:r="${R}"/>`);
    this.declarar(ruta, CTW + ct + '+xml');
    this.relNueva(this.rels, `${R}/${tipo}`, '/' + ruta);
    this[tipo + 'Ruta'] = ruta;
    return this[tipo] = this.x[ruta];
  }
  async guardar() {
    for (const r in this.x) if (this.x[r]) this.zip.file(r, xml(this.x[r]));
    // [Content_Types].xml debe ir primero
    const Z = await libZip(), z = new Z(), fs = Object.values(this.zip.files).filter(f => !f.dir);
    fs.sort((a, b) => (b.name === '[Content_Types].xml') - (a.name === '[Content_Types].xml'));
    for (const f of fs) z.file(f.name, await f.async('uint8array'));
    return z.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: TIPOS.word.mime });
  }
}

const limpiarRsid = s => s.replace(/<w:rsid [^>]*\/>/g, '').replace(/ w:rsid\w*="[^"]*"/g, '').replace(/ xmlns:\w+="[^"]*"/g, '').replace(/\s+/g, ' ');
const firma = n => n ? limpiarRsid(new XMLSerializer().serializeToString(n)) : '';
const fuentesTema = t => {
  const f = {}; if (!t) return f;
  for (const k of ['major', 'minor']) {
    const n = t.getElementsByTagNameNS(A, k + 'Font')[0];
    const g = e => n?.getElementsByTagNameNS(A, e)[0]?.getAttribute('typeface') || '';
    f[k] = { latin: g('latin'), ea: g('ea'), cs: g('cs') };
  }
  return f;
};

async function agregar(base, otro, n, modo) {
  const D = base.d, O = otro.d, pre = `g${n}_`;
  // Espacios de nombres del documento agregado
  const rb = D.documentElement, ro = O.documentElement;
  for (const at of [...ro.attributes]) if (at.name.startsWith('xmlns:') && !rb.hasAttribute(at.name)) rb.setAttributeNS(XMLNS, at.name, at.value);
  const ign = new Set(((rb.getAttributeNS(MC, 'Ignorable') || '') + ' ' + (ro.getAttributeNS(MC, 'Ignorable') || '')).split(/\s+/).filter(p => p && rb.hasAttribute('xmlns:' + p)));
  if (ign.size) { if (!rb.hasAttribute('xmlns:mc')) rb.setAttributeNS(XMLNS, 'xmlns:mc', MC); rb.setAttributeNS(MC, 'mc:Ignorable', [...ign].join(' ')); }

  // ---------- Tema (fuentes y colores) ----------
  const temaDistinto = firma(base.theme?.documentElement) !== firma(otro.theme?.documentElement), ft = fuentesTema(otro.theme);
  const fijarTema = raiz => {
    if (!temaDistinto) return;
    for (const f of todos(raiz, 'rFonts')) for (const [a, d, c] of [['asciiTheme', 'ascii', 'latin'], ['hAnsiTheme', 'hAnsi', 'latin'], ['eastAsiaTheme', 'eastAsia', 'ea'], ['cstheme', 'cs', 'cs']]) {
      const v = val(f, a); if (!v) continue;
      const tf = ft[v.startsWith('major') ? 'major' : 'minor']?.[c];
      if (tf) poner(f, d, tf);
      f.removeAttributeNS(W, a);
    }
    for (const e of raiz.getElementsByTagNameNS(W, '*')) for (const a of ['themeColor', 'themeTint', 'themeShade', 'themeFill', 'themeFillTint', 'themeFillShade']) if (e.hasAttributeNS(W, a)) e.removeAttributeNS(W, a);
  };

  // ---------- Estilos ----------
  if (!base.styles) await base.crearParte('styles', 'styles', 'styles');
  const SB = base.styles.documentElement, SO = otro.styles?.documentElement;
  const mapaB = new Map(hijos(SB, 'style').map(s => [val(s, 'styleId'), s])), mapaO = new Map(SO ? hijos(SO, 'style').map(s => [val(s, 'styleId'), s]) : []);
  // Un estilo con numeración propia (p. ej. «Lista con números») seguiría la cuenta del documento anterior
  const conNumero = id => { for (let s = mapaO.get(id), k = 0; s && k < 20; s = mapaO.get(val(hijo(s, 'basedOn'))), k++) if (todos(s, 'numId').length) return true; return false; };
  const iguales = !todos(O, 'pStyle').some(e => conNumero(val(e))) && !temaDistinto && firma(hijo(SB, 'docDefaults')) === firma(SO && hijo(SO, 'docDefaults')) && [...mapaO].every(([id, s]) => !mapaB.has(id) || firma(mapaB.get(id)) === firma(s));
  const porDefecto = t => [...mapaO.values()].find(s => val(s, 'type') === t && ['1', 'true'].includes(val(s, 'default')));
  const normal = porDefecto('paragraph'), idNormal = normal ? val(normal, 'styleId') : null;
  const estilos = new Map(), nombres = new Set([...mapaB.values()].map(s => val(hijo(s, 'name'))?.toLowerCase()));
  const pendNum = [];
  const estilo = id => {
    if (estilos.has(id)) return estilos.get(id);
    const s = mapaO.get(id);
    if (!s) return id;
    if (iguales && mapaB.has(id)) { estilos.set(id, id); return id; }
    const nid = iguales ? id : pre + id;
    estilos.set(id, nid);
    const c = base.styles.importNode(s, true);
    poner(c, 'styleId', nid);
    const esNormal = s === normal;
    c.removeAttributeNS(W, 'default');
    if (!iguales) {
      poner(c, 'customStyle', '1');
      const nm = hijo(c, 'name'); let v = val(nm) || id, k = n;
      while (nombres.has(`${v} (${k})`.toLowerCase())) k++;
      nombres.add(`${v} (${k})`.toLowerCase());
      if (nm) poner(nm, 'val', `${v} (${k})`);
      hijo(c, 'aliases')?.remove();
      if (esNormal || (val(s, 'type') === 'paragraph' && !hijo(s, 'basedOn'))) bases(c);
    }
    fijarTema(c);
    for (const t of ['basedOn', 'next', 'link']) { const e = hijo(c, t); if (e) mapaO.has(val(e)) ? poner(e, 'val', estilo(val(e))) : e.remove(); }
    pendNum.push(...todos(c, 'numId'));
    SB.append(c);
    return nid;
  };
  // Los valores generales del documento agregado se escriben dentro de su estilo base,
  // porque en el documento final mandan los generales del primero.
  const ORDEN_R = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath'.split(' ');
  const ORDEN_P = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' ');
  function bases(c) {
    const dd = SO && hijo(SO, 'docDefaults'), dsc = c.ownerDocument;
    const mezclar = (tag, def, orden, minimos) => {
      let p = hijo(c, tag);
      if (!p) { p = nuevo(dsc, tag); const r = tag === 'pPr' && hijo(c, 'rPr'); const tb = hijos(c).find(x => ['tblPr', 'trPr', 'tcPr', 'tblStylePr'].includes(x.localName)); c.insertBefore(p, r || tb || null); }
      const de = def ? hijos(def).map(x => dsc.importNode(x, true)) : [];
      for (const m of minimos) { const e = de.find(x => x.localName === m.localName); if (!e) de.push(m); else for (const a of [...m.attributes]) if (a.namespaceURI === W && !e.hasAttributeNS(W, a.localName) && !(a.localName === 'ascii' && e.hasAttributeNS(W, 'asciiTheme')) && !(a.localName === 'hAnsi' && e.hasAttributeNS(W, 'hAnsiTheme'))) poner(e, a.localName, a.value); }
      for (const x of de) {
        const ya = hijo(p, x.localName);
        if (!ya) p.append(x);
        else for (const a of [...x.attributes]) if (a.namespaceURI === W && !ya.hasAttributeNS(W, a.localName) && !(/^(ascii|hAnsi|eastAsia|cs)$/.test(a.localName) && ya.hasAttributeNS(W, a.localName === 'cs' ? 'cstheme' : a.localName + 'Theme')) && !(/Theme$|cstheme/.test(a.localName) && ya.hasAttributeNS(W, a.localName === 'cstheme' ? 'cs' : a.localName.replace('Theme', '')))) poner(ya, a.localName, a.value);
      }
      hijos(p).sort((a, b) => orden.indexOf(a.localName) - orden.indexOf(b.localName)).forEach(x => p.append(x));
    };
    mezclar('pPr', dd && hijo(hijo(dd, 'pPrDefault') || dd, 'pPr'), ORDEN_P, [nuevo(dsc, 'spacing', { before: '0', after: '0', line: '240', lineRule: 'auto' })]);
    mezclar('rPr', dd && hijo(hijo(dd, 'rPrDefault') || dd, 'rPr'), ORDEN_R, [nuevo(dsc, 'rFonts', { ascii: 'Times New Roman', hAnsi: 'Times New Roman' }), nuevo(dsc, 'sz', { val: '20' })]);
  }

  // ---------- Listas ----------
  const nums = new Map(); let NB, abs, sig;
  const lista = async id => {
    if (id === '0' || id == null) return id;
    if (nums.has(id)) return nums.get(id);
    const NO = otro.numbering?.documentElement, num = NO && hijos(NO, 'num').find(x => val(x, 'numId') === id);
    if (!num) return '0';
    if (!NB) {
      NB = (base.numbering || await base.crearParte('numbering', 'numbering', 'numbering')).documentElement;
      sig = Math.max(0, ...hijos(NB, 'num').map(x => +val(x, 'numId'))) + 1; abs = new Map();
    }
    const aid = val(hijo(num, 'abstractNumId'));
    if (!abs.has(aid)) {
      const a = hijos(NO, 'abstractNum').find(x => val(x, 'abstractNumId') === aid);
      const nid = String(Math.max(-1, ...hijos(NB, 'abstractNum').map(x => +val(x, 'abstractNumId'))) + 1);
      abs.set(aid, nid);
      if (a) {
        const c = base.numbering.importNode(a, true);
        poner(c, 'abstractNumId', nid);
        for (const t of ['nsid', 'tmpl']) { const e = hijo(c, t); if (e) poner(e, 'val', (0x10000000 + Math.floor(Math.random() * 0x6fffffff)).toString(16).toUpperCase()); }
        todos(c, 'lvlPicBulletId').forEach(e => e.remove());
        fijarTema(c);
        for (const t of ['pStyle', 'styleLink', 'numStyleLink']) for (const e of todos(c, t)) poner(e, 'val', estilo(val(e)));
        NB.insertBefore(c, hijos(NB, 'num')[0] || hijo(NB, 'numIdMacAtCleanup') || null);
      }
    }
    const c = base.numbering.importNode(num, true), nid = String(sig++);
    nums.set(id, nid);
    poner(c, 'numId', nid); poner(hijo(c, 'abstractNumId'), 'val', abs.get(aid));
    NB.insertBefore(c, hijo(NB, 'numIdMacAtCleanup') || null);
    return nid;
  };

  // ---------- Marcadores ----------
  const usadosM = new Set(todos(D, 'bookmarkStart').map(b => val(b, 'name'))), marc = new Map();
  let maxM = Math.max(0, ...todos(D, 'bookmarkStart').map(b => +val(b, 'id') || 0)) + 1;
  for (const b of todos(O, 'bookmarkStart')) { const m = val(b, 'name'); if (m && m !== '_GoBack' && usadosM.has(m)) marc.set(m, `${m.slice(0, 32)}_g${n}`); }
  const cambiarM = s => s.replace(/[\wÀ-ÿ]+/g, w => marc.get(w) || w);

  // ---------- Partes enlazadas: imágenes, gráficos, encabezados… ----------
  const copiadas = new Map();
  const copiar = async ruta => {
    if (copiadas.has(ruta)) return copiadas.get(ruta);
    const f = otro.zip.file(ruta); if (!f) return null;
    const dst = base.libre(ruta), ct = otro.tipoDe(ruta);
    copiadas.set(ruta, dst);
    const esWord = ct?.startsWith(CTW) && /(header|footer)\+xml$/.test(ct);
    if (esWord) {
      const o = await otro.doc(ruta), c = leer(xml(o));
      base.x[dst] = c;
      await transformar(c.documentElement, ruta, dst);
    } else {
      base.zip.file(dst, await f.async('uint8array'));
      if (otro.zip.file(relsDe(ruta))) {
        const r = leer(xml(await otro.doc(relsDe(ruta))));
        base.x[relsDe(dst)] = r;
        for (const e of [...r.documentElement.children]) if (e.getAttribute('TargetMode') !== 'External') {
          const d = await copiar(resolver(ruta, e.getAttribute('Target')));
          d ? e.setAttribute('Target', '/' + d) : e.remove();
        }
      }
    }
    base.declarar(dst, ct);
    return dst;
  };

  // ---------- Notas al pie, notas finales y comentarios ----------
  const notas = {};
  const nota = async (tipo, id) => {
    const [parte, uno] = tipo;
    const m = notas[parte] ||= new Map();
    if (m.has(id)) return m.get(id);
    const src = otro[parte] && hijos(otro[parte].documentElement, uno).find(x => val(x, 'id') === id);
    if (!src) return null;
    if (!base[parte]) {
      await base.crearParte(parte, parte, parte);
      // separadores obligatorios
      for (const s of hijos(otro[parte].documentElement, uno).filter(x => val(x, 'type'))) base[parte].documentElement.append(base[parte].importNode(s, true));
    }
    const P = base[parte], nid = String(Math.max(0, ...hijos(P.documentElement, uno).map(x => +val(x, 'id'))) + 1);
    m.set(id, nid);
    const c = P.importNode(src, true); poner(c, 'id', nid);
    P.documentElement.append(c);
    await transformar(c, otro[parte + 'Ruta'], base[parte + 'Ruta']);
    return nid;
  };

  // ---------- Aplica todos los cambios a un trozo de contenido ----------
  async function transformar(raiz, rutaO, rutaB) {
    fijarTema(raiz);
    todos(raiz, 'dataBinding').forEach(e => e.remove());
    // Los párrafos sin estilo usan el «Normal» de su propio documento
    if (!iguales && idNormal) for (const p of todos(raiz, 'p')) {
      let pp = hijo(p, 'pPr');
      if (!pp) { pp = nuevo(p.ownerDocument, 'pPr'); p.prepend(pp); }
      if (!hijo(pp, 'pStyle')) pp.prepend(nuevo(p.ownerDocument, 'pStyle', { val: idNormal }));
    }
    for (const t of ['pStyle', 'rStyle', 'tblStyle']) for (const e of todos(raiz, t)) poner(e, 'val', estilo(val(e)));
    if (!iguales) { const tb = porDefecto('table'); if (tb) for (const t of todos(raiz, 'tblPr')) if (!hijo(t, 'tblStyle')) t.prepend(nuevo(t.ownerDocument, 'tblStyle', { val: estilo(val(tb, 'styleId')) })); }
    for (const e of todos(raiz, 'numId')) poner(e, 'val', await lista(val(e)));
    for (const b of [...todos(raiz, 'bookmarkStart'), ...todos(raiz, 'bookmarkEnd')]) {
      const k = 'id' + val(b, 'id'); if (!marc.has(k)) marc.set(k, String(maxM++));
      poner(b, 'id', marc.get(k));
      const nm = val(b, 'name'); if (nm && marc.has(nm)) poner(b, 'name', marc.get(nm));
    }
    if (marc.size) {
      for (const e of todos(raiz, 'instrText')) e.textContent = cambiarM(e.textContent);
      for (const e of todos(raiz, 'fldSimple')) poner(e, 'instr', cambiarM(val(e, 'instr') || ''));
      for (const e of todos(raiz, 'hyperlink')) { const a = val(e, 'anchor'); if (marc.has(a)) poner(e, 'anchor', marc.get(a)); }
    }
    for (const [ref, tipo] of [['footnoteReference', ['footnotes', 'footnote']], ['endnoteReference', ['endnotes', 'endnote']], ['commentReference', ['comments', 'comment']], ['commentRangeStart', ['comments', 'comment']], ['commentRangeEnd', ['comments', 'comment']]])
      for (const e of todos(raiz, ref)) { const i = await nota(tipo, val(e, 'id')); i == null ? e.remove() : poner(e, 'id', i); }
    const relB = await base.relaciones(rutaB), relO = await otro.relaciones(rutaO), hechos = new Map();
    for (const e of [raiz, ...raiz.getElementsByTagName('*')]) for (const a of [...e.attributes]) {
      if (/^(paraId|textId)$/.test(a.localName) && a.prefix) { e.removeAttributeNode(a); continue; }
      if (a.namespaceURI !== R || !a.value) continue;
      if (!hechos.has(a.value)) {
        const r = [...relO.documentElement.children].find(r => r.getAttribute('Id') === a.value);
        let id = null;
        if (r) {
          if (r.getAttribute('TargetMode') === 'External') id = base.relNueva(relB, r.getAttribute('Type'), r.getAttribute('Target'), true);
          else { const d = await copiar(resolver(rutaO, r.getAttribute('Target'))); if (d) id = base.relNueva(relB, r.getAttribute('Type'), '/' + d); }
        }
        hechos.set(a.value, id);
      }
      const id = hechos.get(a.value);
      id ? a.value = id : e.removeAttributeNode(a);
    }
    base.dib ||= 90000;
    for (const e of raiz.getElementsByTagNameNS('*', 'docPr')) e.setAttribute('id', ++base.dib);
  }

  // ---------- Contenido ----------
  const cb = hijo(rb, 'body'), co = hijo(ro, 'body');
  const caja = nuevo(D, 'body');
  for (const c of [...co.childNodes]) caja.append(D.importNode(c, true));
  await transformar(caja, otro.main, base.main);
  for (const e of pendNum) poner(e, 'val', await lista(val(e)));

  // Cada documento conserva su tamaño de hoja, márgenes, encabezado y pie
  let sB = hijo(cb, 'sectPr'), sO = hijo(caja, 'sectPr');
  if (!sB) sB = nuevo(D, 'sectPr'); else sB.remove();
  if (!sO) { sO = sB.cloneNode(true); caja.append(sO); }
  const ult = [...cb.children].at(-1);
  if (ult?.namespaceURI === W && ult.localName === 'p' && !hijo(hijo(ult, 'pPr') || ult, 'sectPr')) {
    let pp = hijo(ult, 'pPr'); if (!pp) { pp = nuevo(D, 'pPr'); ult.prepend(pp); }
    pp.insertBefore(sB, hijo(pp, 'pPrChange') || null);
  } else {
    const p = nuevo(D, 'p'), pp = nuevo(D, 'pPr'), rp = nuevo(D, 'rPr');
    rp.append(nuevo(D, 'sz', { val: '2' })); pp.append(nuevo(D, 'spacing', { before: '0', after: '0', line: '20', lineRule: 'exact' }), rp, sB); p.append(pp); cb.append(p);
  }
  const primera = todos(caja, 'sectPr').find(s => !['sectPrChange'].includes(s.parentNode.localName));
  hijo(primera, 'type')?.remove();
  const ty = nuevo(D, 'type', { val: modo === 'seguido' ? 'continuous' : 'nextPage' });
  primera.insertBefore(ty, hijos(primera).find(x => !['headerReference', 'footerReference', 'footnotePr', 'endnotePr'].includes(x.localName)) || null);
  // Sin esto, Word repetiría el encabezado del documento anterior en el siguiente
  for (const lado of ['footer', 'header']) for (const t of ['first', 'even', 'default']) {
    if (hijos(primera, lado + 'Reference').some(r => val(r, 'type') === t)) continue;
    base.vacios ||= {};
    if (!base.vacios[lado]) {
      const ruta = base.libre(`${dir(base.main)}${lado}_vacio.xml`), rz = lado === 'header' ? 'hdr' : 'ftr';
      base.x[ruta] = leer(`<w:${rz} xmlns:w="${W}"><w:p/></w:${rz}>`);
      base.declarar(ruta, `${CTW}${lado}+xml`);
      base.vacios[lado] = base.relNueva(base.rels, `${R}/${lado}`, '/' + ruta);
    }
    const r = nuevo(D, lado + 'Reference', { type: t }); r.setAttributeNS(R, 'r:id', base.vacios[lado]);
    primera.prepend(r);
  }
  cb.append(...caja.childNodes);
}

export async function unirWord(files, o, prog) {
  prog(0, 'Abriendo');
  const base = await Paquete.abrir(files[0]);
  let max = 0;
  for (const e of base.d.getElementsByTagNameNS('*', 'docPr')) max = Math.max(max, +e.getAttribute('id') || 0);
  base.dib = Math.min(max, 1e9);
  for (let i = 1; i < files.length; i++) {
    prog(i / files.length, `Uniendo ${i + 1} de ${files.length}`);
    await agregar(base, await Paquete.abrir(files[i]), i + 1, o.modo);
    await respiro();
  }
  prog(.95, 'Guardando');
  return [{ name: `${sinExt(files[0].name)}-unido.docx`, blob: await base.guardar() }];
}
