// Herramientas de imágenes
import { Aviso, aBlob, lienzo, sinExt, extDe, respiro } from './util.js';

export async function abrirImagen(file) {
  try { return await createImageBitmap(file, { imageOrientation: 'from-image' }); }
  catch {
    // Safari abre HEIC con <img> aunque createImageBitmap falle
    const url = URL.createObjectURL(file);
    try { const i = new Image(); i.src = url; await i.decode(); return i; }
    catch { throw new Aviso(/hei[cf]/i.test(extDe(file.name)) ? `Este navegador no puede abrir fotos HEIC («${file.name}»). Conviértela a JPG en el iPhone o ábrela en Safari.` : `No se pudo abrir la imagen «${file.name}».`); }
    finally { setTimeout(() => URL.revokeObjectURL(url), 5000); }
  }
}
export const medida = i => [i.naturalWidth || i.width, i.naturalHeight || i.height];

// Orientación EXIF de un JPG (1 = normal)
export function exifGiro(b) {
  if (b[0] !== 0xFF || b[1] !== 0xD8) return 1;
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let p = 2;
  while (p + 4 < b.length && b[p] === 0xFF) {
    const m = b[p + 1], len = v.getUint16(p + 2);
    if (m === 0xE1 && p + 18 < b.length && v.getUint32(p + 4) === 0x45786966) {
      const t = p + 10, le = v.getUint16(t) === 0x4949, d = t + v.getUint32(t + 4, le);
      if (d + 2 > b.length) return 1;
      const n = v.getUint16(d, le);
      for (let i = 0; i < n; i++) {
        const e = d + 2 + i * 12;
        if (e + 10 > b.length) break;
        if (v.getUint16(e, le) === 0x112) return v.getUint16(e + 8, le);
      }
      return 1;
    }
    if (m === 0xDA) break;
    p += 2 + len;
  }
  return 1;
}

const MIME = { jpg: 'image/jpeg', png: 'image/png', webp: 'image/webp' };

export async function convertirImagenes(files, o, prog) {
  const out = [];
  for (const [i, f] of files.entries()) {
    prog(i / files.length, `Convirtiendo ${i + 1} de ${files.length}`);
    const img = await abrirImagen(f);
    let [w, h] = medida(img);
    const max = +o.tam, k = max && Math.max(w, h) > max ? max / Math.max(w, h) : 1;
    const [c, x] = lienzo(w * k, h * k, o.formato === 'jpg' ? '#fff' : null);
    x.imageSmoothingQuality = 'high';
    x.drawImage(img, 0, 0, c.width, c.height);
    const b = await aBlob(c, MIME[o.formato], +o.calidad);
    if (b.type !== MIME[o.formato]) throw new Aviso('Este navegador no puede crear WebP. Elige JPG o PNG.');
    out.push({ name: `${sinExt(f.name)}.${o.formato}`, blob: b });
    img.close?.(); c.width = 0;
    await respiro();
  }
  return out;
}

export async function unirImagenes(files, o, prog) {
  const imgs = [];
  for (const [i, f] of files.entries()) { prog(i / files.length * .7, `Abriendo ${i + 1} de ${files.length}`); imgs.push(await abrirImagen(f)); }
  const m = imgs.map(medida), sep = +o.sep, cajas = [];
  let W, H;
  if (o.forma === 'vertical') {
    W = Math.max(...m.map(a => a[0])); let y = 0;
    for (const [w, h] of m) { const hh = h * W / w; cajas.push([0, y, W, hh]); y += hh + sep; }
    H = y - sep;
  } else if (o.forma === 'horizontal') {
    H = Math.max(...m.map(a => a[1])); let x = 0;
    for (const [w, h] of m) { const ww = w * H / h; cajas.push([x, 0, ww, H]); x += ww + sep; }
    W = x - sep;
  } else {
    const cols = Math.ceil(Math.sqrt(m.length)), filas = Math.ceil(m.length / cols);
    const cw = Math.max(...m.map(a => a[0])), ch = Math.max(...m.map(a => a[1]));
    W = cols * cw + (cols - 1) * sep; H = filas * ch + (filas - 1) * sep;
    m.forEach(([w, h], i) => {
      const k = Math.min(cw / w, ch / h), ww = w * k, hh = h * k;
      cajas.push([(i % cols) * (cw + sep) + (cw - ww) / 2, Math.floor(i / cols) * (ch + sep) + (ch - hh) / 2, ww, hh]);
    });
  }
  // Los navegadores de celular no pasan de unos 16 megapíxeles por lienzo
  const k = Math.min(1, Math.sqrt(16e6 / (W * H)), 8000 / Math.max(W, H));
  const [c, x] = lienzo(W * k, H * k, o.formato === 'png' ? null : '#fff');
  x.imageSmoothingQuality = 'high';
  imgs.forEach((im, i) => x.drawImage(im, ...cajas[i].map(v => v * k)));
  prog(.9, 'Guardando');
  return [{ name: `imagen-unida.${o.formato}`, blob: await aBlob(c, MIME[o.formato], .92) }];
}
