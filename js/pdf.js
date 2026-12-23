// Herramientas de PDF
import { Aviso, libPDF, libPdfjs, aBlob, lienzo, sinExt, rangos, respiro, tipoDe } from './util.js';
import { abrirImagen, medida, exifGiro } from './imagen.js';

const pdfBlob = b => new Blob([b], { type: 'application/pdf' });

export async function abrirPDF(file) {
  const { PDFDocument } = await libPDF();
  const bytes = new Uint8Array(await file.arrayBuffer());
  try { return await PDFDocument.load(bytes, { updateMetadata: false }); }
  catch (e) {
    if (/encrypt/i.test(e.message)) throw new Aviso(`«${file.name}» está protegido con contraseña. Quítasela primero y vuelve a agregarlo.`);
    throw new Aviso(`«${file.name}» está dañado o no es un PDF válido.`);
  }
}

export async function verPDF(file) {
  const lib = await libPdfjs();
  try {
    return await lib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), isEvalSupported: false, standardFontDataUrl: new URL('../vendor/standard_fonts/', import.meta.url).href }).promise;
  } catch (e) {
    if (e.name === 'PasswordException') throw new Aviso(`«${file.name}» está protegido con contraseña.`);
    throw new Aviso(`«${file.name}» está dañado o no es un PDF válido.`);
  }
}

export async function pintar(page, escala, giro = 0) {
  let vp = page.getViewport({ scale: escala, rotation: (page.rotate + giro) % 360 });
  const tope = Math.sqrt(16e6 / (vp.width * vp.height));
  if (tope < 1) vp = page.getViewport({ scale: escala * tope, rotation: (page.rotate + giro) % 360 });
  const [c, x] = lienzo(vp.width, vp.height, '#fff');
  await page.render({ canvasContext: x, viewport: vp }).promise;
  return c;
}

// Deja los formularios como texto fijo: así dos PDF con campos del mismo nombre no se pisan
async function aplanado(file) {
  const d = await abrirPDF(file);
  try {
    if (d.getForm().getFields().length) { d.getForm().flatten(); return await (await libPDF()).PDFDocument.load(await d.save()); }
    return d;
  } catch { return abrirPDF(file); }
}

const A4 = [595.28, 841.89], CARTA = [612, 792];

async function ponerImagen(doc, file, o) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const png = bytes[0] === 0x89 && bytes[1] === 0x50, jpg = bytes[0] === 0xFF && bytes[1] === 0xD8;
  let im;
  try {
    if (png) im = await doc.embedPng(bytes);
    else if (jpg && exifGiro(bytes) === 1) im = await doc.embedJpg(bytes);
  } catch { /* se intenta con el navegador */ }
  if (!im) {
    const b = await abrirImagen(file), [w, h] = medida(b), k = Math.min(1, Math.sqrt(16e6 / (w * h)));
    const [c, x] = lienzo(w * k, h * k, '#fff');
    x.drawImage(b, 0, 0, c.width, c.height); b.close?.();
    im = await doc.embedJpg(await (await aBlob(c, 'image/jpeg', .93)).arrayBuffer());
    c.width = 0;
  }
  const m = +(o.margen ?? 0);
  if (o.hoja === 'imagen') {
    const k = Math.min(1, 1400 / Math.max(im.width, im.height));
    const w = im.width * k, h = im.height * k;
    doc.addPage([w + 2 * m, h + 2 * m]).drawImage(im, { x: m, y: m, width: w, height: h });
  } else {
    let [W, H] = o.hoja === 'a4' ? A4 : CARTA;
    if (im.width > im.height) [W, H] = [H, W];
    const k = Math.min((W - 2 * m) / im.width, (H - 2 * m) / im.height), w = im.width * k, h = im.height * k;
    doc.addPage([W, H]).drawImage(im, { x: (W - w) / 2, y: (H - h) / 2, width: w, height: h });
  }
}

// Une PDF, Word e imágenes, en el orden de la lista, en un solo PDF
export async function unirTodo(files, o, prog) {
  const { PDFDocument } = await libPDF();
  const out = await PDFDocument.create();
  for (const [i, f] of files.entries()) {
    prog(i / files.length, `Uniendo ${i + 1} de ${files.length}`);
    const t = tipoDe(f);
    if (t === 'img') await ponerImagen(out, f, { hoja: 'carta', margen: 0, ...o });
    else {
      let src;
      if (t === 'word') { const { wordAPdf } = await import('./word-pdf.js'); src = await PDFDocument.load(await wordAPdf(f)); }
      else src = await aplanado(f);
      (await out.copyPages(src, src.getPageIndices())).forEach(p => out.addPage(p));
    }
    await respiro();
  }
  prog(.97, 'Guardando');
  return [{ name: `${sinExt(files[0].name)}${files.length > 1 ? '-unido' : ''}.pdf`, blob: pdfBlob(await out.save()) }];
}

export async function dividir([file], o, prog) {
  const { PDFDocument } = await libPDF();
  const src = await abrirPDF(file), n = src.getPageCount(), base = sinExt(file.name);
  let grupos;
  if (o.modo === 'cada') grupos = Array.from({ length: n }, (_, i) => [i]);
  else if (o.modo === 'n') {
    const k = Math.floor(+o.cada);
    if (!(k >= 1)) throw new Aviso('Escribe cada cuántas páginas quieres cortar.');
    grupos = [];
    for (let i = 0; i < n; i += k) grupos.push(Array.from({ length: Math.min(k, n - i) }, (_, j) => i + j));
  } else { grupos = rangos(o.paginas, n); if (o.junto) grupos = [grupos.flat()]; }
  const out = [], d = String(n).length;
  for (const [i, g] of grupos.entries()) {
    prog(i / grupos.length, `Archivo ${i + 1} de ${grupos.length}`);
    const doc = await PDFDocument.create();
    (await doc.copyPages(src, g)).forEach(p => doc.addPage(p));
    const et = g.length === 1 ? `pagina-${String(g[0] + 1).padStart(d, '0')}` : o.junto && o.modo === 'rangos' ? 'paginas' : `paginas-${g[0] + 1}-a-${g.at(-1) + 1}`;
    out.push({ name: `${base}-${et}.pdf`, blob: pdfBlob(await doc.save()) });
    await respiro();
  }
  return out;
}

export async function organizar(paginas, prog) {
  const { PDFDocument, degrees } = await libPDF();
  const out = await PDFDocument.create(), docs = new Map();
  // Las páginas de un mismo PDF se copian juntas para no repetir sus imágenes y fuentes
  for (const f of new Set(paginas.map(p => p.file))) {
    const mias = paginas.filter(p => p.file === f), copias = await out.copyPages(await aplanado(f), mias.map(p => p.i));
    mias.forEach((p, k) => docs.set(p, copias[k]));
  }
  for (const [i, p] of paginas.entries()) {
    prog(i / paginas.length, `Página ${i + 1} de ${paginas.length}`);
    const c = docs.get(p);
    if (p.giro) c.setRotation(degrees((c.getRotation().angle + p.giro) % 360));
    out.addPage(c);
  }
  return [{ name: `${sinExt(paginas[0].file.name)}-ordenado.pdf`, blob: pdfBlob(await out.save()) }];
}

export async function comprimir([file], o, prog) {
  const { PDFDocument, PDFName, PDFRawStream, PDFNumber } = await libPDF();
  let bytes;
  if (o.modo === 'texto') {
    const doc = await abrirPDF(file), N = s => PDFName.of(s);
    const ims = doc.context.enumerateIndirectObjects().filter(([, x]) => x instanceof PDFRawStream && x.dict.lookup(N('Subtype')) === N('Image'));
    for (const [i, [ref, s]] of ims.entries()) {
      prog(i / ims.length, `Imagen ${i + 1} de ${ims.length}`);
      const f = s.dict.lookup(N('Filter')), jpeg = f === N('DCTDecode') || (f?.size?.() === 1 && f.lookup(0) === N('DCTDecode'));
      if (!jpeg || s.contents.length < 20000 || s.dict.has(N('Decode')) || s.dict.has(N('Mask'))) continue;
      const cs = s.dict.lookup(N('ColorSpace'));
      // Sólo RGB y grises: CMYK o tintas planas cambiarían de color
      const icc = cs?.lookup && cs.lookup(0) === N('ICCBased') ? cs.lookup(1).dict.lookup(N('N'))?.asNumber() : 0;
      if (!(cs === N('DeviceRGB') || cs === N('DeviceGray') || icc === 3 || icc === 1)) continue;
      try {
        const b = await createImageBitmap(new Blob([s.contents], { type: 'image/jpeg' }), { imageOrientation: 'none' });
        const k = Math.min(1, 1600 / Math.max(b.width, b.height));
        const [c, x] = lienzo(b.width * k, b.height * k);
        x.imageSmoothingQuality = 'high'; x.drawImage(b, 0, 0, c.width, c.height); b.close();
        const nuevo = new Uint8Array(await (await aBlob(c, 'image/jpeg', .68)).arrayBuffer());
        if (nuevo.length < s.contents.length * .9) {
          const d = s.dict.clone();
          d.set(N('Width'), PDFNumber.of(c.width)); d.set(N('Height'), PDFNumber.of(c.height));
          d.set(N('ColorSpace'), N('DeviceRGB')); d.set(N('BitsPerComponent'), PDFNumber.of(8));
          d.set(N('Filter'), N('DCTDecode')); d.delete(N('DecodeParms')); d.set(N('Length'), PDFNumber.of(nuevo.length));
          doc.context.assign(ref, PDFRawStream.of(d, nuevo));
        }
        c.width = 0;
      } catch { /* esa imagen se queda igual */ }
    }
    bytes = await doc.save({ useObjectStreams: true });
  } else {
    const v = await verPDF(file), doc = await PDFDocument.create();
    for (let i = 1; i <= v.numPages; i++) {
      prog((i - 1) / v.numPages, `Página ${i} de ${v.numPages}`);
      const p = await v.getPage(i), vp = p.getViewport({ scale: 1 }), c = await pintar(p, 110 / 72);
      const im = await doc.embedJpg(await (await aBlob(c, 'image/jpeg', .6)).arrayBuffer());
      doc.addPage([vp.width, vp.height]).drawImage(im, { x: 0, y: 0, width: vp.width, height: vp.height });
      c.width = 0; p.cleanup();
    }
    v.destroy();
    bytes = await doc.save();
  }
  if (bytes.length >= file.size * .98) return Object.assign([{ name: file.name, blob: file }], { nota: 'Este PDF ya estaba bien comprimido: no se pudo bajar más, así que te dejo el original.' });
  return Object.assign([{ name: `${sinExt(file.name)}-comprimido.pdf`, blob: pdfBlob(bytes) }], { antes: file.size });
}

export async function pdfAImagenes(files, o, prog) {
  const out = [];
  for (const file of files) {
    const v = await verPDF(file), d = String(v.numPages).length;
    const pags = o.paginas?.trim() ? rangos(o.paginas, v.numPages).flat() : Array.from({ length: v.numPages }, (_, i) => i);
    for (const [k, i] of pags.entries()) {
      prog(k / pags.length, `Página ${k + 1} de ${pags.length}`);
      const p = await v.getPage(i + 1), c = await pintar(p, +o.ppp / 72);
      out.push({ name: `${sinExt(file.name)}-${String(i + 1).padStart(d, '0')}.${o.formato}`, blob: await aBlob(c, o.formato === 'png' ? 'image/png' : 'image/jpeg', .9) });
      c.width = 0; p.cleanup();
    }
    v.destroy();
  }
  return out;
}

// Ubica un texto respetando páginas giradas. (u,v) va de 0 a 1 desde la esquina de arriba a la izquierda, como se ve
function lugar(page) {
  const r = ((page.getRotation().angle % 360) + 360) % 360, { x, y, width: w, height: h } = page.getCropBox();
  const W = r % 180 ? h : w, H = r % 180 ? w : h;
  const pt = (px, py) => r === 0 ? [x + px, y + h - py] : r === 90 ? [x + py, y + px] : r === 180 ? [x + w - px, y + py] : [x + w - py, y + h - px];
  return { r, W, H, pt };
}
const limpio = (font, t) => { try { font.encodeText(t); return t; } catch { throw new Aviso('Ese texto tiene un símbolo o emoji que no se puede escribir en el PDF. Quítalo e intenta de nuevo.'); } };

export async function numerar([file], o, prog) {
  const { StandardFonts, degrees, rgb } = await libPDF();
  const doc = await abrirPDF(file), f = await doc.embedFont(StandardFonts.Helvetica), ps = doc.getPages();
  const saltar = o.portada ? 1 : 0, total = ps.length - saltar, ini = Math.floor(+o.inicio) || 1;
  prog(.3, 'Numerando');
  ps.slice(saltar).forEach((p, i) => {
    const n = ini + i, t = o.estilo === 'de' ? `${n} de ${ini + total - 1}` : o.estilo === 'pag' ? `Página ${n}` : `${n}`;
    const { r, W, H, pt } = lugar(p), s = 11, w = f.widthOfTextAtSize(t, s), [v, h] = o.lugar.split('-');
    const [x, y] = pt(h === 'izq' ? 36 : h === 'der' ? W - 36 - w : (W - w) / 2, v === 'arriba' ? 34 : H - 26);
    p.drawText(t, { x, y, size: s, font: f, color: rgb(.15, .15, .2), rotate: degrees(r) });
  });
  return [{ name: `${sinExt(file.name)}-numerado.pdf`, blob: pdfBlob(await doc.save()) }];
}

export async function marcaAgua([file], o, prog) {
  const { StandardFonts, degrees, rgb } = await libPDF();
  if (!o.texto.trim()) throw new Aviso('Escribe el texto de la marca de agua.');
  const doc = await abrirPDF(file), f = await doc.embedFont(StandardFonts.HelveticaBold), t = limpio(f, o.texto.trim());
  const col = { gris: rgb(.45, .45, .5), rojo: rgb(.85, .15, .15), azul: rgb(.31, .36, 1) }[o.color];
  prog(.3, 'Aplicando');
  for (const p of doc.getPages()) {
    const { r, W, H, pt } = lugar(p), ang = o.forma === 'diagonal' ? Math.atan2(H, W) : 0;
    const largo = o.forma === 'diagonal' ? Math.hypot(W, H) * .62 : W * .7;
    const s = Math.min(largo / f.widthOfTextAtSize(t, 1), H * .2), w = f.widthOfTextAtSize(t, s), alto = s * .7;
    const cx = W / 2 - Math.cos(ang) * w / 2 + Math.sin(ang) * alto / 2, cy = H / 2 + Math.sin(ang) * w / 2 + Math.cos(ang) * alto / 2;
    const [x, y] = pt(cx, cy);
    p.drawText(t, { x, y, size: s, font: f, color: col, opacity: +o.fuerza, rotate: degrees(r + ang * 180 / Math.PI) });
  }
  return [{ name: `${sinExt(file.name)}-con-marca.pdf`, blob: pdfBlob(await doc.save()) }];
}
