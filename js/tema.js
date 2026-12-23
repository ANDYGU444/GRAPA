// Se carga antes de pintar para que no parpadee
window.ponerTema = t => {
  const o = t === 'oscuro' || (t !== 'claro' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.documentElement.dataset.tema = o ? 'oscuro' : 'claro';
  document.querySelector('meta[name=theme-color]').content = o ? '#0A0C15' : '#EEF0F8';
};
window.temaGuardado = () => { try { return localStorage.getItem('grapa-tema') || 'auto'; } catch { return 'auto'; } };
ponerTema(temaGuardado());
matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => ponerTema(temaGuardado()));
