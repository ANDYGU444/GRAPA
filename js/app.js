import { $, $$, el, Aviso, TIPOS, tipoDe, extDe, sinExt, peso, libZip, script } from './util.js';
import * as pdf from './pdf.js';
import * as imagen from './imagen.js';

const TACTIL = matchMedia('(pointer:coarse)').matches;
const op = (v, t, d) => ({ v, t, d });
const HOJA = { id: 'hoja', tipo: 'lista', t: 'Tamaño de hoja', def: 'carta', ops: [op('carta', 'Carta'), op('a4', 'A4'), op('imagen', 'Del tamaño de cada imagen')] };
const FORMATO = (a, def) => ({ id: 'formato', tipo: 'lista', t: 'Formato', def, ops: a.map(v => op(v, v.toUpperCase())) });

// de: tipos que acepta · fig: dibujo de la lista · min/max: cantidad de archivos
const HERR = [
  { id: 'unir-pdf', g: 'Unir', n: 'Unir PDF', d: 'Junta varios PDF en uno, en el orden que quieras.', de: ['pdf'], min: 2, fig: [['pdf', 'pdf'], 'pdf'], boton: 'Unir PDF', corre: pdf.unirTodo },
  { id: 'unir-word', g: 'Unir', n: 'Unir Word', d: 'Junta varios Word. Cada uno conserva su letra, listas, imágenes y encabezados.', de: ['word'], min: 2, fig: [['word', 'word'], 'word'], boton: 'Unir Word',
    ops: [{ id: 'modo', tipo: 'elige', t: 'Entre un documento y otro', def: 'pagina', ops: [op('pagina', 'Empezar en hoja nueva'), op('seguido', 'Seguir de corrido', 'El siguiente empieza donde termina el anterior.')] }],
    corre: async (...a) => (await import('./word-unir.js')).unirWord(...a) },
  { id: 'mezclar', g: 'Unir', n: 'Mezclar todo en un PDF', d: 'Combina PDF, Word y fotos en un solo PDF.', de: ['pdf', 'word', 'img'], min: 2, fig: [['word', 'img', 'pdf'], 'pdf'], boton: 'Crear PDF', ops: [{ ...HOJA, t: 'Hoja para las fotos' }], corre: pdf.unirTodo },
  { id: 'unir-imagenes', g: 'Unir', n: 'Unir imágenes', d: 'Pega varias fotos en una sola imagen.', de: ['img'], min: 2, fig: [['img', 'img'], 'img'], boton: 'Unir imágenes',
    ops: [{ id: 'forma', tipo: 'elige', t: 'Acomodo', def: 'vertical', ops: [op('vertical', 'Una debajo de otra'), op('horizontal', 'Una al lado de otra'), op('cuadricula', 'En cuadrícula')] }, { id: 'sep', tipo: 'lista', t: 'Espacio entre fotos', def: '0', ops: [op('0', 'Sin espacio'), op('12', 'Poco'), op('40', 'Bastante')] }, FORMATO(['jpg', 'png'], 'jpg')], corre: imagen.unirImagenes },

  { id: 'word-a-pdf', g: 'Convertir', n: 'Word a PDF', d: 'Convierte .docx a PDF con texto que se puede seleccionar.', de: ['word'], min: 1, fig: [['word'], 'pdf'], boton: 'Convertir a PDF', separado: true,
    corre: async (fs, o, p) => { const { wordAPdf } = await import('./word-pdf.js'), r = []; for (const [i, f] of fs.entries()) { p(i / fs.length + .05, `Convirtiendo ${i + 1} de ${fs.length}`); r.push({ name: sinExt(f.name) + '.pdf', blob: new Blob([await wordAPdf(f)], { type: 'application/pdf' }) }); } return r; } },
  { id: 'pdf-a-word', g: 'Convertir', n: 'PDF a Word', d: 'Saca el texto de un PDF para editarlo en Word.', de: ['pdf'], min: 1, fig: [['pdf'], 'word'], boton: 'Convertir a Word',
    ops: [{ id: 'modo', tipo: 'elige', t: '¿Qué necesitas?', def: 'texto', ops: [op('texto', 'Editar el texto', 'Rehace los párrafos. Las tablas quedan con tabulaciones y las imágenes no se copian.'), op('imagen', 'Que se vea igual', 'Cada página queda como imagen; el texto no se edita.')] }],
    corre: async (...a) => (await import('./pdf-word.js')).pdfAWord(...a) },
  { id: 'imagenes-a-pdf', g: 'Convertir', n: 'Imágenes a PDF', d: 'Pasa fotos a un PDF, una por hoja.', de: ['img'], min: 1, fig: [['img', 'img'], 'pdf'], boton: 'Crear PDF',
    ops: [HOJA, { id: 'margen', tipo: 'lista', t: 'Margen', def: '0', ops: [op('0', 'Sin margen'), op('18', 'Pequeño'), op('42', 'Grande')] }], corre: pdf.unirTodo },
  { id: 'pdf-a-imagenes', g: 'Convertir', n: 'PDF a imágenes', d: 'Guarda cada página como JPG o PNG.', de: ['pdf'], min: 1, fig: [['pdf'], 'img'], boton: 'Convertir a imágenes',
    ops: [FORMATO(['jpg', 'png'], 'jpg'), { id: 'ppp', tipo: 'lista', t: 'Calidad', def: '150', ops: [op('96', 'Liviana, para pantalla'), op('150', 'Normal'), op('300', 'Alta, para imprimir')] }, { id: 'paginas', tipo: 'texto', t: 'Páginas', ph: 'Todas', ay: 'Vacío para todas, o por ejemplo 1-3, 5.' }], corre: pdf.pdfAImagenes },
  { id: 'convertir-imagenes', g: 'Convertir', n: 'Convertir imágenes', d: 'Cambia entre JPG, PNG y WebP, o hazlas más livianas.', de: ['img'], min: 1, fig: [['img'], 'img'], boton: 'Convertir',
    ops: [FORMATO(['jpg', 'png', 'webp'], 'jpg'), { id: 'tam', tipo: 'lista', t: 'Tamaño máximo', def: '0', ops: [op('0', 'Original'), op('2560', '2560 px'), op('1600', '1600 px'), op('1080', '1080 px')] }, { id: 'calidad', tipo: 'lista', t: 'Calidad (JPG y WebP)', def: '0.88', ops: [op('0.95', 'Máxima'), op('0.88', 'Buena'), op('0.7', 'Liviana')] }], corre: imagen.convertirImagenes },

  { id: 'organizar', g: 'Arreglar un PDF', n: 'Organizar páginas', d: 'Mueve, gira o quita páginas. También puedes mezclar páginas de varios PDF.', de: ['pdf'], min: 1, fig: [['pdf'], 'pdf'], boton: 'Guardar PDF', paginas: true },
  { id: 'dividir', g: 'Arreglar un PDF', n: 'Dividir PDF', d: 'Saca las páginas que necesitas o sepáralo en partes.', de: ['pdf'], min: 1, max: 1, fig: [['pdf'], ['pdf', 'pdf']], boton: 'Dividir',
    ops: [{ id: 'modo', tipo: 'elige', t: 'Cómo dividirlo', def: 'rangos', ops: [op('rangos', 'Escoger páginas'), op('cada', 'Cada página por aparte'), op('n', 'Cortar cada cierta cantidad')] }, { id: 'paginas', tipo: 'texto', t: 'Páginas', ph: '1-3, 5', ay: 'Cada grupo separado por coma sale en su propio archivo.', si: o => o.modo === 'rangos' }, { id: 'junto', tipo: 'marca', t: 'Juntar todo en un solo PDF', def: false, si: o => o.modo === 'rangos' }, { id: 'cada', tipo: 'numero', t: 'Páginas por archivo', def: '2', si: o => o.modo === 'n' }], corre: pdf.dividir },
  { id: 'comprimir', g: 'Arreglar un PDF', n: 'Comprimir PDF', d: 'Baja el peso para enviarlo por correo o WhatsApp.', de: ['pdf'], min: 1, max: 1, fig: [['pdf'], 'pdf'], boton: 'Comprimir',
    ops: [{ id: 'modo', tipo: 'elige', t: 'Cuánto comprimir', def: 'texto', ops: [op('texto', 'Recomendado', 'Aligera las fotos y deja el texto intacto.'), op('max', 'Lo más posible', 'Convierte cada página en imagen: el texto ya no se podrá seleccionar.')] }], corre: pdf.comprimir },
  { id: 'numerar', g: 'Arreglar un PDF', n: 'Numerar páginas', d: 'Agrega el número a cada hoja.', de: ['pdf'], min: 1, max: 1, fig: [['pdf'], 'pdf'], boton: 'Numerar',
    ops: [{ id: 'lugar', tipo: 'lista', t: 'Dónde', def: 'abajo-centro', ops: [op('abajo-centro', 'Abajo, al centro'), op('abajo-der', 'Abajo, a la derecha'), op('abajo-izq', 'Abajo, a la izquierda'), op('arriba-centro', 'Arriba, al centro'), op('arriba-der', 'Arriba, a la derecha')] }, { id: 'estilo', tipo: 'lista', t: 'Cómo se escribe', def: 'solo', ops: [op('solo', '1, 2, 3'), op('pag', 'Página 1'), op('de', '1 de 10')] }, { id: 'inicio', tipo: 'numero', t: 'Empezar en', def: '1' }, { id: 'portada', tipo: 'marca', t: 'No numerar la portada', def: false }], corre: pdf.numerar },
  { id: 'marca-de-agua', g: 'Arreglar un PDF', n: 'Marca de agua', d: 'Escribe un texto transparente sobre cada hoja.', de: ['pdf'], min: 1, max: 1, fig: [['pdf'], 'pdf'], boton: 'Poner marca',
    ops: [{ id: 'texto', tipo: 'texto', t: 'Texto', def: 'BORRADOR' }, { id: 'forma', tipo: 'lista', t: 'Posición', def: 'diagonal', ops: [op('diagonal', 'En diagonal'), op('recta', 'Recta, al centro')] }, { id: 'color', tipo: 'lista', t: 'Color', def: 'gris', ops: [op('gris', 'Gris'), op('rojo', 'Rojo'), op('azul', 'Azul')] }, { id: 'fuerza', tipo: 'lista', t: 'Intensidad', def: '0.2', ops: [op('0.12', 'Suave'), op('0.2', 'Media'), op('0.4', 'Fuerte')] }], corre: pdf.marcaAgua },
];

const TRAZO = {
  subir: 'M12 19V5M6 11l6-6 6 6', bajar: 'M12 5v14M6 13l6 6 6-6', quitar: 'M6 6l12 12M18 6L6 18', giro: 'M20 12a8 8 0 1 1-2.6-5.9M20 3v5h-5', izq: 'M15 5l-7 7 7 7', der: 'M9 5l7 7-7 7', flecha: 'M4 12h15M13 6l6 6-6 6',
};
const icono = n => { const s = document.createElementNS('http://www.w3.org/2000/svg', 'svg'); s.setAttribute('viewBox', '0 0 24 24'); s.setAttribute('aria-hidden', 'true'); s.classList.add('sol'); const p = document.createElementNS(s.namespaceURI, 'path'); p.setAttribute('d', TRAZO[n]); s.append(p); return s; };
const botonIcono = (n, t, f, dis) => el('button', { class: 'icono', type: 'button', 'aria-label': t, title: t, onclick: f, disabled: dis }, icono(n));
const SIGLA = { pdf: 'PDF', word: 'DOC', img: 'IMG' };
const papel = t => el('span', { class: `pap ${t}` }, SIGLA[t]);
const figura = ([a, b]) => el('span', { class: 'fig', 'aria-hidden': 'true' }, el('span', { class: 'fig', style: 'gap:0' }, a.map(papel)), icono('flecha'), el('span', { class: 'fig', style: 'gap:0' }, [b].flat().map(papel)));
const acepta = de => de.flatMap(t => [...TIPOS[t].ext.map(e => '.' + e), TIPOS[t].mime]).join(',');
const NOMBRES = { pdf: 'PDF', word: 'Word (.docx)', img: 'imágenes' };
const enLista = a => a.length < 2 ? a[0] : `${a.slice(0, -1).join(', ')} y ${a.at(-1)}`;

function elegir(de, multiple, f) {
  const i = el('input', { type: 'file', accept: acepta(de), multiple });
  i.addEventListener('change', () => { if (i.files.length) f([...i.files]); i.remove(); });
  i.hidden = true; document.body.append(i); i.click(); // Safari necesita que esté en la página
}

let sigId = 1, bolsa = []; // archivos elegidos en el inicio, listos para la herramienta que se abra
const envolver = f => ({ id: sigId++, file: f, tipo: tipoDe(f) });
let urls = [];
const urlDe = b => { const u = URL.createObjectURL(b); urls.push(u); return u; };
function rechazo(f) {
  const e = extDe(f.name);
  return e === 'doc' ? `«${f.name}» es un Word antiguo (.doc). Ábrelo en Word y guárdalo como .docx.` : `«${f.name}» no sirve aquí.`;
}

/* ---------- Avisos ---------- */
let tToast;
function toast(txt, accion, f) {
  const t = $('#toast'); t.replaceChildren(txt, accion ? el('button', { onclick: f }, accion) : ''); t.hidden = false;
  clearTimeout(tToast); if (!accion) tToast = setTimeout(() => t.hidden = true, 5000);
}

/* ---------- Inicio ---------- */
function inicio() {
  document.title = 'Grapa: une y convierte tus archivos';
  const agregar = fs => { const ok = fs.filter(tipoDe), mal = fs.find(f => !tipoDe(f)); bolsa.push(...ok.map(envolver)); inicio(); if (mal) toast(rechazo(mal)); };
  const tipos = [...new Set(bolsa.map(b => b.tipo))];
  const sirve = h => !bolsa.length || (tipos.every(t => h.de.includes(t)) && bolsa.length >= h.min && bolsa.length <= (h.max ?? Infinity) && !(h.id === 'mezclar' && tipos.length < 2 && tipos[0] !== 'word'));
  const lista = HERR.filter(sirve), grupos = [...new Set(lista.map(h => h.g))];
  const mesa = el('section', { class: 'mesa' },
    el('h1', {}, 'Une y convierte tus archivos'),
    el('p', {}, 'PDF, Word e imágenes. Todo se hace en este equipo: tus archivos no se suben a ningún lado.'),
    bolsa.length ? el('div', { class: 'tengo' }, el('ul', {}, bolsa.map(b => el('li', {}, b.file.name))), el('button', { type: 'button', onclick: () => { bolsa = []; inicio(); } }, 'Quitar archivos')) : null,
    el('button', { class: 'soltar', type: 'button', onclick: () => elegir(['pdf', 'word', 'img'], true, agregar) }, bolsa.length ? 'Agregar más' : 'Elegir archivos', el('small', {}, TACTIL ? 'Y te muestro qué puedes hacer con ellos' : 'O suéltalos aquí y te muestro qué puedes hacer')));
  $('#vista').replaceChildren(el('div', { class: 'inicio' }, mesa,
    el('div', { class: 'grupos' }, bolsa.length && lista.length ? el('p', { style: 'margin:0', role: 'status' }, bolsa.length === 1 ? 'Con este archivo puedes:' : `Con estos ${bolsa.length} archivos puedes:`) : null,
      lista.length ? grupos.map(g => el('section', {}, el('h2', {}, g), el('ul', { class: 'filas' }, lista.filter(h => h.g === g).map(h => el('li', {}, el('a', { class: 'fila', href: `#${h.id}` }, figura(h.fig), el('span', {}, el('b', {}, h.n), el('span', { class: 'd' }, h.d)))))))) : el('p', { class: 'vacio' }, 'Ninguna herramienta usa esa combinación de archivos. Quita alguno.'))));
  soltarEn = [mesa, agregar];
}

/* ---------- Herramienta ---------- */
function herramienta(h) {
  document.title = `${h.n} · Grapa`;
  const fs = [], o = {}, pags = [];
  for (const c of h.ops || []) o[c.id] = c.def ?? '';
  let estado = 'editar', viva = true, orden;
  const varios = (h.max ?? 2) > 1;
  const zona = el('div', { class: 'panel' }), izq = el('div'), der = el('div', { class: 'lateral' });
  zona.append(izq, der);
  $('#vista').replaceChildren(el('div', { class: 'herr' }, el('a', { class: 'volver', href: '#inicio' }, icono('izq'), 'Todas las herramientas'), el('div', { class: 'cab' }, el('h1', {}, h.n), el('p', {}, h.d)), zona));
  salir = () => { viva = false; orden?.destroy(); };

  async function meter(nuevos) {
    const bien = nuevos.filter(f => h.de.includes(tipoDe(f))), mal = nuevos.find(f => !h.de.includes(tipoDe(f)));
    if (mal) toast(rechazo(mal));
    if (!bien.length) return;
    estado = 'editar';
    if (!varios) fs.length = 0;
    const items = (varios ? bien : bien.slice(0, 1)).map(envolver);
    fs.push(...items); dibujar();
    for (const it of items) {
      if (!viva) return;
      try {
        if (it.tipo === 'img') it.foto = urlDe(it.file);
        else if (it.tipo === 'pdf') {
          const v = await pdf.verPDF(it.file); it.n = v.numPages;
          if (h.paginas) {
            const mias = Array.from({ length: v.numPages }, (_, i) => ({ id: sigId++, file: it.file, i, giro: 0 }));
            pags.push(...mias); dibujar();
            for (const p of mias) { if (!viva) break; if (!pags.includes(p)) continue; p.foto = await fotoPagina(v, p.i + 1, 220); const im = $(`[data-id="${p.id}"] img`, izq); if (im) im.src = p.foto; }
          } else it.foto = await fotoPagina(v, 1, 110);
          v.destroy();
        }
      } catch (e) { it.error = e instanceof Aviso ? e.message : 'No se pudo abrir.'; }
      if (viva && !h.paginas) dibujar(); else if (it.error && viva) { toast(it.error); fs.splice(fs.indexOf(it), 1); dibujar(); }
    }
  }
  async function fotoPagina(v, n, ancho) {
    const p = await v.getPage(n), vp = p.getViewport({ scale: 1 }), c = await pdf.pintar(p, ancho / Math.min(vp.width, vp.height) * .8);
    const b = await new Promise(r => c.toBlob(r, 'image/jpeg', .8)); c.width = 0; p.cleanup(); return urlDe(b);
  }
  const cambio = () => { if (estado === 'listo') estado = 'editar'; dibujar(); }; // un resultado viejo no debe quedar a la vista
  const mover = (a, i, d) => { const [x] = a.splice(i, 1); a.splice(i + d, 0, x); };
  const tras = (sel, id) => requestAnimationFrame(() => $(`[data-id="${id}"] ${sel}:not(:disabled)`, izq)?.focus());

  function listaArchivos() {
    return el('ul', { class: `archivos ${varios && fs.length > 1 ? 'mover' : ''}` }, fs.map((it, i) => el('li', { 'data-id': it.id },
      el('span', { class: 'mini' }, it.foto ? el('img', { src: it.foto, alt: '' }) : papel(it.tipo)),
      el('span', { class: 'nom' }, el('b', {}, it.file.name), el('span', {}, it.error || `${it.n ? `${it.n} ${it.n === 1 ? 'página' : 'páginas'}, ` : ''}${peso(it.file.size)}`)),
      el('span', { class: 'acc' },
        varios && fs.length > 1 ? [botonIcono('subir', `Subir ${it.file.name}`, () => { mover(fs, i, -1); cambio(); tras('.icono', it.id); }, i === 0), botonIcono('bajar', `Bajar ${it.file.name}`, () => { mover(fs, i, 1); cambio(); tras('.icono:nth-child(2)', it.id); }, i === fs.length - 1)] : null,
        botonIcono('quitar', `Quitar ${it.file.name}`, () => { fs.splice(i, 1); cambio(); })))));
  }
  function listaPaginas() {
    return el('ul', { class: 'hojas' }, pags.map((p, i) => el('li', { 'data-id': p.id },
      el('span', { class: 'foto' }, el('img', { src: p.foto || 'data:image/gif;base64,R0lGODlhAQABAAAAACw=', alt: '', class: p.giro % 180 ? 'lado' : '', style: `transform:rotate(${p.giro}deg)` })),
      el('span', { class: 'n' }, `Página ${i + 1}`),
      el('span', { class: 'acc' },
        botonIcono('izq', `Mover página ${i + 1} hacia atrás`, () => { mover(pags, i, -1); cambio(); tras('.icono', p.id); }, i === 0),
        botonIcono('giro', `Girar página ${i + 1}`, () => { p.giro = (p.giro + 90) % 360; cambio(); tras('.icono:nth-child(2)', p.id); }),
        botonIcono('quitar', `Quitar página ${i + 1}`, () => { pags.splice(i, 1); if (!pags.length) fs.length = 0; cambio(); }),
        botonIcono('der', `Mover página ${i + 1} hacia adelante`, () => { mover(pags, i, 1); cambio(); tras('.icono:last-child', p.id); }, i === pags.length - 1)))));
  }
  function campo(c) {
    const cambia = v => { o[c.id] = v; if (h.ops.some(x => x.si)) pintarOps(); };
    if (c.tipo === 'elige') return el('fieldset', { class: 'campo' }, el('legend', {}, c.t), el('div', { class: 'elige' }, c.ops.map(x => el('label', {}, el('input', { type: 'radio', name: c.id, value: x.v, checked: o[c.id] === x.v, onchange: () => cambia(x.v) }), el('span', {}, el('b', {}, x.t), x.d ? el('small', {}, x.d) : null)))));
    if (c.tipo === 'marca') return el('label', { class: 'marca' }, el('input', { type: 'checkbox', checked: o[c.id], onchange: e => cambia(e.target.checked) }), el('span', {}, c.t));
    const e = c.tipo === 'lista' ? el('select', { onchange: e => cambia(e.target.value) }, c.ops.map(x => el('option', { value: x.v, selected: x.v === o[c.id] }, x.t)))
      : el('input', { type: c.tipo === 'numero' ? 'number' : 'text', min: c.tipo === 'numero' ? '1' : null, value: o[c.id], placeholder: c.ph || '', autocomplete: 'off', oninput: e => o[c.id] = e.target.value });
    return el('label', { class: 'campo' }, el('span', {}, c.t), e, c.ay ? el('small', {}, c.ay) : null);
  }
  const caja = el('div', { class: 'opciones' });
  function pintarOps() { const foco = document.activeElement, k = foco?.name && caja.contains(foco) ? foco.value : null; caja.replaceChildren(...(h.ops || []).filter(c => !c.si || c.si(o)).map(campo)); if (k) $$('input', caja).find(i => i.value === k)?.focus(); }
  if (h.ops) pintarOps();

  function dibujar() {
    if (!viva) return;
    orden?.destroy(); orden = null;
    zona.classList.toggle('lleno', fs.length > 0);
    const que = varios ? 'archivos' : 'archivo';
    const boton = el('button', { class: `agregar ${fs.length ? 'corto' : ''}`, type: 'button', onclick: () => elegir(h.de, varios, meter) }, fs.length ? (varios ? 'Agregar más' : 'Cambiar archivo') : `Elegir ${que}`, fs.length ? '' : el('small', {}, `${TACTIL ? '' : `O ${varios ? 'suéltalos' : 'suéltalo'} aquí. `}Acepta ${enLista(h.de.map(t => NOMBRES[t]))}.`));
    const lista = fs.length ? (h.paginas ? listaPaginas() : listaArchivos()) : '';
    izq.replaceChildren(lista, boton);
    const arr = h.paginas ? pags : fs;
    if (varios && arr.length > 1) script('sortable.min.js').then(() => { if (lista.isConnected) orden = window.Sortable.create(lista, { animation: 150, delay: 180, delayOnTouchOnly: true, filter: 'button', preventOnFilter: false, ghostClass: 'fantasma', onEnd: e => { if (e.oldIndex !== e.newIndex) { mover(arr, e.oldIndex, e.newIndex - e.oldIndex); setTimeout(cambio); } } }); }).catch(() => {});
    if (estado === 'editar') lateral();
  }
  function lateral(msj) {
    if (!fs.length) return der.replaceChildren();
    const falta = h.min - fs.length, malo = fs.find(f => f.error);
    der.replaceChildren(...[h.ops ? caja : null, msj ? el('p', { class: 'error', role: 'alert' }, msj) : null,
      el('div', { class: 'accion' }, falta > 0 ? el('p', { class: 'falta' }, falta === 1 ? 'Agrega al menos un archivo más.' : `Agrega ${falta} archivos.`) : malo ? el('p', { class: 'error' }, malo.error, ' Quítalo de la lista para seguir.') : null,
        el('button', { class: 'btn', type: 'button', disabled: falta > 0 || !!malo, onclick: correr }, h.boton))].filter(Boolean));
  }
  async function correr() {
    estado = 'trabajando';
    const barra = el('i'), txt = el('span', { role: 'status' }, 'Preparando');
    der.replaceChildren(el('div', { class: 'prog' }, txt, el('div', {}, barra)));
    izq.inert = true;
    const prog = (p, t) => { barra.style.transform = `scaleX(${Math.max(.03, Math.min(1, p))})`; if (t) txt.textContent = t; };
    try {
      const r = h.paginas ? await pdf.organizar(pags, prog) : await h.corre(fs.map(f => f.file), { ...o }, prog);
      if (viva) await listo(r);
    } catch (e) {
      console.error(e); estado = 'editar';
      if (viva) lateral(e instanceof Aviso ? e.message : 'Algo falló con este archivo. Prueba con otro, o con menos archivos a la vez si son muy pesados.');
    } finally { izq.inert = false; }
  }
  async function listo(r) {
    let fin = r[0];
    if (r.length > 1) {
      const Z = await libZip(), z = new Z(), ya = new Set();
      for (const a of r) { let n = a.name, k = 2; while (ya.has(n.toLowerCase())) n = a.name.replace(/(\.\w+)$/, ` (${k++})$1`); ya.add(n.toLowerCase()); z.file(n, a.blob); }
      fin = { name: `${sinExt(fs[0].file.name)}-${h.id}.zip`, blob: await z.generateAsync({ type: 'blob' }) };
    }
    if (!viva) return;
    estado = 'listo';
    const ext = '.' + extDe(fin.name), nombre = el('input', { type: 'text', value: sinExt(fin.name), autocomplete: 'off', spellcheck: false });
    const final = () => (nombre.value.trim().replace(/[\\/:*?"<>|]+/g, '-') || 'archivo') + ext;
    const bajar = () => { if (window.guardarArchivo) return guardarArchivo(fin.blob, final()).catch(() => toast('No se guardó el archivo.')); const a = el('a', { href: urlDe(fin.blob), download: final() }); document.body.append(a); a.click(); a.remove(); };
    const arch = () => new File([fin.blob], final(), { type: fin.blob.type });
    let comp = false; try { comp = navigator.canShare?.({ files: [arch()] }) && matchMedia('(pointer:coarse)').matches; } catch { /* no se puede compartir */ }
    const det = r.antes ? `De ${peso(r.antes)} a ${peso(fin.blob.size)}.` : r.length > 1 ? `${r.length} archivos en un .zip de ${peso(fin.blob.size)}.` : `Pesa ${peso(fin.blob.size)}.`;
    const t = el('h2', { tabindex: '-1' }, 'Listo');
    der.replaceChildren(el('div', { class: 'listo' }, t, el('p', {}, r.nota || det),
      el('label', { class: 'campo' }, el('span', {}, 'Nombre del archivo'), nombre, el('small', {}, `Se guarda como ${ext}`)),
      el('div', { class: 'dos' }, el('button', { class: 'btn', type: 'button', onclick: bajar }, 'Descargar'), comp ? el('button', { class: 'btn suave', type: 'button', onclick: () => navigator.share({ files: [arch()] }).catch(e => { if (e.name !== 'AbortError') toast('No se pudo compartir. Descárgalo y envíalo desde tus archivos.'); }) }, 'Compartir') : null),
      el('button', { class: 'btn suave', type: 'button', onclick: () => { estado = 'editar'; lateral(); } }, 'Volver a las opciones')));
    t.focus({ preventScroll: true }); der.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }

  // Al soltar durante el trabajo no se toca la lista
  soltarEn = [zona, n => estado !== 'trabajando' && meter(n)];
  dibujar();
  if (bolsa.length) { const b = bolsa.map(x => x.file); bolsa = []; meter(b); }
}

/* ---------- Rutas ---------- */
let soltarEn = [], salir = null;
function ruta(e) {
  salir?.(); salir = null; urls.forEach(URL.revokeObjectURL, URL); urls = [];
  const h = HERR.find(h => h.id === location.hash.replace(/^#\/?/, ''));
  h ? herramienta(h) : inicio();
  if (e) { scrollTo(0, 0); $('#vista').focus({ preventScroll: true }); }
}
addEventListener('hashchange', ruta);

/* ---------- Arrastrar y pegar ---------- */
let dentro = 0;
const conArchivos = e => e.dataTransfer?.types.includes('Files');
addEventListener('dragenter', e => { if (conArchivos(e)) { dentro++; soltarEn[0]?.classList.add('encima'); } });
addEventListener('dragleave', e => { if (conArchivos(e) && --dentro <= 0) { dentro = 0; soltarEn[0]?.classList.remove('encima'); } });
addEventListener('dragover', e => { if (conArchivos(e)) e.preventDefault(); });
addEventListener('drop', e => { if (!conArchivos(e)) return; e.preventDefault(); dentro = 0; soltarEn[0]?.classList.remove('encima'); const f = [...e.dataTransfer.files]; if (f.length) soltarEn[1]?.(f); });
addEventListener('paste', e => { const f = [...(e.clipboardData?.files || [])]; if (f.length) soltarEn[1]?.(f); });

/* ---------- Ajustes, instalación y uso sin internet ---------- */
const dlg = $('#ajustes'), instalada = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone;
const esIOS = /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
let invitacion;
function estInst() {
  $('#est-inst').textContent = window.VISTA_PREVIA ? 'El botón Instalar aparece cuando la publiques.' : instalada() ? 'Ya está instalada.' : esIOS ? 'En Safari toca Compartir y luego «Agregar a inicio».' : invitacion ? 'Usa el botón Instalar de arriba.' : 'Búscala en el menú del navegador, en «Instalar app» o «Agregar a pantalla principal».';
  $('#instalar').hidden = window.VISTA_PREVIA || instalada() || !(invitacion || esIOS);
}
$('#abrir-ajustes').onclick = () => { $(`[name=tema][value=${temaGuardado()}]`).checked = true; ($(`[name=color][value=${colorGuardado()}]`) || $('[name=color]')).checked = true; estInst(); dlg.showModal(); };
$('[data-cerrar]').onclick = () => dlg.close();
dlg.onclick = e => { if (e.target === dlg) dlg.close(); };
$$('[name=color]').forEach(r => r.onchange = () => { try { localStorage.setItem('grapa-color', r.value); } catch { /* sin memoria */ } ponerColor(r.value); });
$$('[name=tema]').forEach(r => r.onchange = () => { try { localStorage.setItem('grapa-tema', r.value); } catch { /* sin memoria */ } ponerTema(r.value); });
addEventListener('beforeinstallprompt', e => { e.preventDefault(); invitacion = e; estInst(); });
addEventListener('appinstalled', () => { invitacion = null; estInst(); toast('Instalada. Ya puedes abrirla como cualquier app.'); });
$('#instalar').onclick = async () => { if (!invitacion) return $('#abrir-ajustes').click(); invitacion.prompt(); await invitacion.userChoice; invitacion = null; estInst(); };
const red = () => $('#sinred').hidden = navigator.onLine; addEventListener('online', red); addEventListener('offline', red); red(); estInst();

const estRed = t => $('#est-red').textContent = t;
if (window.VISTA_PREVIA) estRed('Se activa cuando la publiques.');
else if ('serviceWorker' in navigator) {
  const habia = !!navigator.serviceWorker.controller; let recarga = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (habia && !recarga) { recarga = true; location.reload(); } });
  navigator.serviceWorker.register('sw.js').then(reg => {
    navigator.serviceWorker.ready.then(() => estRed('Listo: ya funciona sin conexión.'));
    const avisar = w => w && toast('Hay una versión nueva.', 'Actualizar', () => w.postMessage('actualizar'));
    if (reg.waiting && habia) avisar(reg.waiting);
    reg.addEventListener('updatefound', () => { const w = reg.installing; w.addEventListener('statechange', () => { if (w.state === 'installed' && navigator.serviceWorker.controller) avisar(w); }); });
  }).catch(e => { console.error(e); estRed('No se pudo preparar. Revisa tu conexión y recarga.'); });
} else estRed('Necesita abrirse desde una dirección https.');

ruta();
