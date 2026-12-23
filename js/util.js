// Utilidades compartidas
export const $ = (s, r = document) => r.querySelector(s);
export const $$ = (s, r = document) => [...r.querySelectorAll(s)];

export function el(tag, props = {}, ...kids) {
  const n = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (v == null || v === false) continue;
    if (k === 'class') n.className = v;
    else if (k.startsWith('on')) n.addEventListener(k.slice(2), v);
    else if (k in n && k !== 'list' && k !== 'form') n[k] = v;
    else n.setAttribute(k, v === true ? '' : v);
  }
  n.append(...kids.flat().filter(k => k != null && k !== false));
  return n;
}

// Error pensado para mostrarse tal cual a la persona
export class Aviso extends Error {}

const cargados = {};
export function script(nombre) {
  return cargados[nombre] ||= new Promise((ok, mal) => {
    const s = el('script', { src: `vendor/${nombre}`, onload: ok, onerror: () => { delete cargados[nombre]; s.remove(); mal(new Aviso('No se pudo cargar una parte de la app. Recárgala e intenta otra vez.')); } });
    document.head.append(s);
  });
}
export const libPDF = async () => { await script('pdf-lib.min.js'); return window.PDFLib; };
export const libZip = async () => { await script('jszip.min.js'); return window.JSZip; };

let _pdfjs;
export async function libPdfjs() {
  if (!_pdfjs) {
    _pdfjs = await import('../vendor/pdf.min.js');
    _pdfjs.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdf.worker.min.js', import.meta.url).href;
  }
  return _pdfjs;
}

export const TIPOS = {
  pdf: { ext: ['pdf'], mime: 'application/pdf' },
  word: { ext: ['docx'], mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  img: { ext: ['jpg', 'jpeg', 'png', 'webp', 'gif', 'bmp', 'avif', 'heic', 'heif', 'jfif'], mime: 'image/*' },
};
export const extDe = n => (n.match(/\.([a-z0-9]+)$/i)?.[1] || '').toLowerCase();
export const sinExt = n => n.replace(/\.[a-z0-9]+$/i, '');
export function tipoDe(f) {
  const e = extDe(f.name);
  for (const t in TIPOS) if (TIPOS[t].ext.includes(e)) return t;
  if (f.type === 'application/pdf') return 'pdf';
  if (f.type.startsWith('image/') && !f.type.includes('svg')) return 'img';
  if (f.type === TIPOS.word.mime) return 'word';
  return null;
}
export const peso = b => b < 1024 ? `${b} B` : b < 1048576 ? `${Math.round(b / 1024)} KB` : `${(b / 1048576).toFixed(1).replace('.', ',')} MB`;

export function aBlob(canvas, tipo = 'image/jpeg', q = 0.9) {
  return new Promise((ok, mal) => canvas.toBlob(b => b ? ok(b) : mal(new Aviso('La imagen es demasiado grande para este equipo.')), tipo, q));
}
export function lienzo(w, h, fondo) {
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h));
  const x = c.getContext('2d');
  if (!x) throw new Aviso('La imagen es demasiado grande para este equipo.');
  if (fondo) { x.fillStyle = fondo; x.fillRect(0, 0, c.width, c.height); }
  return [c, x];
}
export const respiro = () => new Promise(r => setTimeout(r));

// "1-3, 5" -> [[0,1,2],[4]]
export function rangos(texto, total) {
  const partes = texto.split(/[,;]+/).map(s => s.trim()).filter(Boolean);
  if (!partes.length) throw new Aviso('Escribe qué páginas quieres, por ejemplo 1-3, 5.');
  return partes.map(p => {
    const m = p.match(/^(\d+)(?:\s*[-–a]\s*(\d+))?$/);
    if (!m) throw new Aviso(`No entendí «${p}». Escríbelo así: 1-3, 5.`);
    const a = +m[1], b = +(m[2] || m[1]);
    if (a < 1 || b < 1 || a > total || b > total) throw new Aviso(`El documento tiene ${total} páginas; «${p}» se sale de ahí.`);
    const r = [];
    for (let i = a; a <= b ? i <= b : i >= b; a <= b ? i++ : i--) r.push(i - 1);
    return r;
  });
}
