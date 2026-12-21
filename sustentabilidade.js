/* Carrossel de sustentabilidade */
const slidesSustentabilidade = Array.from(document.querySelectorAll('.carrossel-galeria .galeria-slide'));
const carouselSustentabilidade = document.querySelector('.carrossel-galeria');
const botaoAnterior = document.querySelector('.galeria-btn.prev');
const botaoProximo = document.querySelector('.galeria-btn.next');
let slideAtual = 0;
let intervaloSustentabilidade;
function mostrarSlide(index) {
    if (!slidesSustentabilidade.length || !Number.isInteger(index)) return;
    slideAtual = (index + slidesSustentabilidade.length) % slidesSustentabilidade.length;
    slidesSustentabilidade.forEach((slide, i) => {
        const ativo = i === slideAtual;
        slide.classList.toggle('active', ativo);
        slide.setAttribute('aria-hidden', String(!ativo));
    });
}
function pararSlides() { clearInterval(intervaloSustentabilidade); intervaloSustentabilidade = undefined; }
function iniciarSlides() {
    pararSlides();
    if (slidesSustentabilidade.length > 1 && !document.hidden && !window.matchMedia('(prefers-reduced-motion: reduce)').matches)
        intervaloSustentabilidade = setInterval(() => mostrarSlide(slideAtual + 1), 5000);
}
if (slidesSustentabilidade.length > 1 && carouselSustentabilidade && botaoAnterior && botaoProximo) {
    mostrarSlide(0);
    botaoAnterior.addEventListener('click', () => { mostrarSlide(slideAtual - 1); iniciarSlides(); });
    botaoProximo.addEventListener('click', () => { mostrarSlide(slideAtual + 1); iniciarSlides(); });
    carouselSustentabilidade.addEventListener('mouseenter', pararSlides);
    carouselSustentabilidade.addEventListener('mouseleave', iniciarSlides);
    carouselSustentabilidade.addEventListener('focusin', pararSlides);
    carouselSustentabilidade.addEventListener('focusout', e => { if (!carouselSustentabilidade.contains(e.relatedTarget)) iniciarSlides(); });
    document.addEventListener('visibilitychange', () => document.hidden ? pararSlides() : iniciarSlides());
    
      // Deslizar horizontalmente sobre a imagem; rolagem vertical continua livre.
      (() => {
        const area = carouselSustentabilidade.querySelector('.galeria-slides');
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
          mostrarSlide(slideAtual + (dx < 0 ? 1 : -1));
          iniciarSlides();
        }, { passive: true });
      })();
iniciarSlides();
}
