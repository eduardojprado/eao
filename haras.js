/* Carrossel Haras Baviera */
const harasSlides = Array.from(document.querySelectorAll('.galeria-slide'));
const harasDots = Array.from(document.querySelectorAll('.galeria-indicador'));
const harasPrev = document.querySelector('.galeria-btn.prev');
const harasNext = document.querySelector('.galeria-btn.next');
const harasCarousel = document.querySelector('.carrossel-galeria');
let harasAtual = 0;
let harasInterval;
function mostrarHaras(index) {
    if (!harasSlides.length || !Number.isInteger(index)) return;
    harasAtual = (index + harasSlides.length) % harasSlides.length;
    harasSlides.forEach((slide, i) => {
        const ativo = i === harasAtual;
        slide.classList.toggle('active', ativo);
        slide.setAttribute('aria-hidden', String(!ativo));
        harasDots[i]?.classList.toggle('active', ativo);
        harasDots[i]?.setAttribute('aria-current', ativo ? 'true' : 'false');
    });
}
function pararHaras() { clearInterval(harasInterval); harasInterval = undefined; }
function iniciarHaras() {
    pararHaras();
    if (harasSlides.length > 1 && !document.hidden && !window.matchMedia('(prefers-reduced-motion: reduce)').matches)
        harasInterval = window.setInterval(() => mostrarHaras(harasAtual + 1), 5000);
}
if (harasSlides.length && harasSlides.length === harasDots.length) {
    mostrarHaras(0);
    harasNext?.addEventListener('click', () => { mostrarHaras(harasAtual + 1); iniciarHaras(); });
    harasPrev?.addEventListener('click', () => { mostrarHaras(harasAtual - 1); iniciarHaras(); });
    harasDots.forEach(dot => dot.addEventListener('click', () => {
        const index = Number(dot.dataset.slide);
        if (Number.isInteger(index) && index >= 0 && index < harasSlides.length) { mostrarHaras(index); iniciarHaras(); }
    }));
    harasCarousel?.addEventListener('mouseenter', pararHaras);
    harasCarousel?.addEventListener('mouseleave', iniciarHaras);
    harasCarousel?.addEventListener('focusin', pararHaras);
    harasCarousel?.addEventListener('focusout', e => { if (!harasCarousel.contains(e.relatedTarget)) iniciarHaras(); });
    document.addEventListener('visibilitychange', () => document.hidden ? pararHaras() : iniciarHaras());
    
      // Deslizar horizontalmente sobre a imagem; rolagem vertical continua livre.
      (() => {
        const area = harasCarousel.querySelector('.galeria-slides');
        if (!area) return;
        let inicio = null;
        area.addEventListener('touchstart', e => {
          inicio = e.touches.length === 1
            ? { x: e.touches[0].clientX, y: e.touches[0].clientY } : null;
        }, { passive: true });
        area.addEventListener('touchcancel', () => { inicio = null; }, { passive: true });
        area.addEventListener('touchend', e => {
          if (!inicio || e.changedTouches.length !== 1) { inicio = null; return; }
          const dx = e.changedTouches[0].clientX - inicio.x;
          const dy = e.changedTouches[0].clientY - inicio.y;
          inicio = null;
          if (Math.abs(dx) < 50 || Math.abs(dx) <= Math.abs(dy) * 1.2) return;
          mostrarHaras(harasAtual + (dx < 0 ? 1 : -1));
          iniciarHaras();
        }, { passive: true });
      })();
iniciarHaras();
}
