// Sólo para la vista previa dentro de Claude: aquí no hay instalación ni descargas normales
window.VISTA_PREVIA = true;
window.guardarArchivo = async (blob, nombre) => {
  const d = await window.claude?.use('downloads');
  if (!d) throw new Error('sin descargas');
  await d.save({ filename: nombre, data: blob });
};
const seguirTema = () => { const t = document.documentElement.dataset.theme; if (t && temaGuardado() === 'auto') ponerTema(t === 'dark' ? 'oscuro' : 'claro'); };
new MutationObserver(seguirTema).observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
seguirTema();
