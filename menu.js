/* Menu principal compartilhado da EAO. */
(() => {
  const toggle = document.querySelector('.menu-mobile-toggle');
  const menu = document.getElementById('menu-principal');
  if (!toggle || !menu) return;
  const fechar = () => { menu.classList.remove('is-open'); toggle.setAttribute('aria-expanded','false'); toggle.setAttribute('aria-label','Abrir menu'); };
  toggle.addEventListener('click', () => { const aberto = menu.classList.toggle('is-open'); toggle.setAttribute('aria-expanded',String(aberto)); toggle.setAttribute('aria-label',aberto?'Fechar menu':'Abrir menu'); });
  menu.addEventListener('click', e => { if(e.target.closest('a')) fechar(); });
  document.addEventListener('keydown', e => { if(e.key==='Escape') fechar(); });
})();
