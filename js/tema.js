// Se carga antes de pintar para que no parpadee
window.ponerTema = t => {
  const o = t === 'oscuro' || (t !== 'claro' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.documentElement.dataset.tema = o ? 'oscuro' : 'claro';
  pintarBarra();
};
// La barra del sistema usa el mismo tono que el fondo de la app
window.pintarBarra = () => {
  const d = document.documentElement.dataset, c = d.color || 'azul';
  const claro = { azul: '#EFF2F8', violeta: '#F3EEFF', turquesa: '#EBF8F9', verde: '#EDF7F2', coral: '#FFF3EF', rosa: '#FDF0F4' };
  const oscuro = { azul: '#0F1126', violeta: '#130E26', turquesa: '#08181F', verde: '#09171A', coral: '#1F1012', rosa: '#1C0B18' };
  document.querySelector('meta[name=theme-color]').content = (d.tema === 'oscuro' ? oscuro : claro)[c] || claro.azul;
};
window.temaGuardado = () => { try { return localStorage.getItem('grapa-tema') || 'auto'; } catch { return 'auto'; } };
ponerTema(temaGuardado());
matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => ponerTema(temaGuardado()));
window.colorGuardado = () => { try { return localStorage.getItem('grapa-color') || 'azul'; } catch { return 'azul'; } };
window.ponerColor = c => { document.documentElement.dataset.color = c; pintarBarra(); };
ponerColor(colorGuardado());
