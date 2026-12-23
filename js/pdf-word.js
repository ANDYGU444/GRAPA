// PDF -> Word. Dos formas: texto editable (reconstruye párrafos) o cada página como imagen.
import { libZip, aBlob, sinExt, TIPOS } from './util.js';
import { verPDF, pintar } from './pdf.js';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const esc = s => s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const tw = pt => Math.round(pt * 20);

async function lineas(page) {
  const [tc] = await Promise.all([page.getTextContent(), page.getOperatorList()]); // la lista carga los nombres de las fuentes
  const vp = page.getViewport({ scale: 1 }), ls = []; let l;
  for (const it of tc.items) {
    if (!it.str) continue;
    const [a, b, , , e, f] = it.transform, [x, y] = vp.convertToViewportPoint(e, f), tam = Math.hypot(a, b) || it.height;
    let nom = ''; try { nom = page.commonObjs.get(it.fontName)?.name || ''; } catch { /* sin nombre */ }
    if (!l || Math.abs(l.y - y) > tam * .45 || x < l.fin - tam * 2) { if (!it.str.trim()) continue; ls.push(l = { y, x, fin: x, tam, t: [] }); }
    const hueco = x - l.fin;
    if (l.t.length && it.str.trim()) { const ant = l.t.at(-1); if (hueco > tam * 1.6) ant.s = ant.s.trimEnd() + '\t'; else if (hueco > tam * .18 && !/\s$/.test(ant.s)) ant.s += ' '; }
    const n = /bold|black|heavy|semibold|demi/i.test(nom), c = /italic|oblique/i.test(nom), serif = tc.styles[it.fontName]?.fontFamily === 'serif' || /times|serif|roman|georgia|garamond|cambria/i.test(nom) && !/sans/i.test(nom);
    const u = l.t.at(-1);
    if (u && u.n === n && u.c === c && u.serif === serif && Math.abs(u.tam - tam) < .6) u.s += it.str; else l.t.push({ s: it.str, n, c, serif, tam });
    if (it.str.trim()) { l.fin = Math.max(l.fin, x + it.width); l.tam = Math.max(l.tam, tam); }
  }
  return ls.filter(l => l.t.some(t => t.s.trim()));
}

function parrafos(ls, W) {
  const izq = Math.min(...ls.map(l => l.x)), der = Math.max(...ls.map(l => l.fin)), ps = []; let p, ant;
  for (const l of ls) {
    const s0 = l.t.map(t => t.s).join(''), item = /^\s*([•▪◦‣\-–—●○■]|\(?\d{1,3}[.)]|[a-z][.)])\s/i.test(s0);
    const sigue = p && ant && !item && Math.abs(ant.tam - l.tam) < 1 && l.y > ant.y && l.y - ant.y < l.tam * 1.75 && ant.fin > izq + (der - izq) * .8 && l.x <= ant.x + 2 + (p.item ? 40 : 0) && !s0.includes('\t') && !p.tab;
    if (sigue) {
      const u = p.t.at(-1);
      if (/[a-záéíóúñü]-$/i.test(u.s)) u.s = u.s.slice(0, -1); else if (!/\s$/.test(u.s)) u.s += ' ';
      p.t.push(...l.t); p.n++;
    } else {
      const centro = Math.abs((l.x - izq) - (der - l.fin)) < 8 && l.x - izq > 18 || Math.abs((l.x + l.fin) / 2 - W / 2) < 5 && l.x - izq > 18;
      ps.push(p = { t: [...l.t], n: 1, item, tab: s0.includes('\t'), centro, sangria: centro ? 0 : l.x - izq, antes: ant && l.y > ant.y ? Math.max(0, l.y - ant.y - l.tam * 1.2) : 0 });
    }
    ant = l;
  }
  return { ps, izq, der };
}

const correr = t => `<w:r><w:rPr><w:rFonts w:ascii="${t.serif ? 'Times New Roman' : 'Arial'}" w:hAnsi="${t.serif ? 'Times New Roman' : 'Arial'}" w:cs="Arial"/>${t.n ? '<w:b/>' : ''}${t.c ? '<w:i/>' : ''}<w:sz w:val="${Math.max(2, Math.round(t.tam * 2))}"/></w:rPr>${t.s.split('\t').map(x => x ? `<w:t xml:space="preserve">${esc(x)}</w:t>` : '').join('<w:tab/>')}</w:r>`;

export async function pdfAWord(files, o, prog) {
  const Z = await libZip(), out = [];
  for (const file of files) {
    const v = await verPDF(file), zip = new Z(), rels = []; let cuerpo = '', escaneadas = 0;
    for (let i = 1; i <= v.numPages; i++) {
      prog((i - 1) / v.numPages, `Página ${i} de ${v.numPages}`);
      const page = await v.getPage(i), vp = page.getViewport({ scale: 1 });
      const ls = o.modo === 'texto' ? await lineas(page) : [];
      let xml = '', m = { l: 0, r: 0, t: 0, b: 0 };
      if (ls.length) {
        const { ps, izq, der } = parrafos(ls, vp.width);
        m = { l: Math.max(18, Math.min(izq, 100)), r: Math.max(18, Math.min(vp.width - der, 90)), t: Math.max(18, Math.min(ls[0].y - ls[0].tam, 90)), b: 28 };
        xml = ps.map((p, k) => `<w:p><w:pPr><w:spacing w:before="${k ? tw(Math.min(p.antes, 60)) : 0}" w:after="0"/>${p.sangria > 6 ? `<w:ind w:left="${tw(p.sangria)}"/>` : ''}${p.centro ? '<w:jc w:val="center"/>' : ''}</w:pPr>${p.t.map(correr).join('')}</w:p>`).join('');
      } else {
        if (o.modo === 'texto') escaneadas++;
        const c = await pintar(page, 150 / 72), id = rels.length + 1;
        zip.file(`word/media/p${id}.jpg`, await (await aBlob(c, 'image/jpeg', .85)).arrayBuffer()); rels.push(id); c.width = 0;
        const cx = Math.round(vp.width * 12700 * .995), cy = Math.round((vp.height - 4) * 12700 * .985);
        xml = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Página ${i}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="p${id}.jpg"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId${id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
      }
      const ap = vp.width > vp.height;
      const sec = `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="${tw(vp.width)}" w:h="${tw(vp.height)}"${ap ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${tw(m.t)}" w:right="${tw(m.r)}" w:bottom="${tw(m.b)}" w:left="${tw(m.l)}" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;
      if (i < v.numPages) { const k = xml.lastIndexOf('</w:pPr>'); xml = xml.slice(0, k) + sec + xml.slice(k); cuerpo += xml; } else cuerpo += xml + sec;
      page.cleanup();
    }
    v.destroy();
    const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', PK = 'http://schemas.openxmlformats.org/package/2006/', OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
    zip.file('[Content_Types].xml', `${H}<Types xmlns="${PK}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
    zip.file('_rels/.rels', `${H}<Relationships xmlns="${PK}relationships"><Relationship Id="rId1" Type="${OD}officeDocument" Target="word/document.xml"/></Relationships>`);
    zip.file('word/_rels/document.xml.rels', `${H}<Relationships xmlns="${PK}relationships">${rels.map(i => `<Relationship Id="rId${i}" Type="${OD}image" Target="media/p${i}.jpg"/>`).join('')}</Relationships>`);
    zip.file('word/document.xml', `${H}<w:document ${NS}><w:body>${cuerpo}</w:body></w:document>`);
    out.push({ name: `${sinExt(file.name)}.docx`, blob: await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: TIPOS.word.mime }) });
    if (escaneadas) out.nota = `${escaneadas === 1 ? 'Una página era una foto o escaneo' : `${escaneadas} páginas eran fotos o escaneos`}, sin texto que copiar: quedaron como imagen dentro del Word.`;
  }
  return out;
}
