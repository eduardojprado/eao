/* EAO - carrossel principal e menu da pagina inicial. */
'use strict';


const slides = Array.from(document.querySelectorAll('.inicio-carrossel .inicio-slide'));
const dots = Array.from(document.querySelectorAll('.inicio-indicadores .inicio-indicador'));
const carousel = document.querySelector('.inicio-carrossel');
const prevBtn = document.querySelector('.inicio-carrossel-btn.prev');
const nextBtn = document.querySelector('.inicio-carrossel-btn.next');
let currentSlide = 0;
let slideInterval;
const reduzMovimento = window.matchMedia('(prefers-reduced-motion: reduce)');

function showSlide(index) {
    if (!slides.length || !Number.isInteger(index)) return;
    currentSlide = (index + slides.length) % slides.length;
    slides.forEach((slide, i) => {
        const ativo = i === currentSlide;
        slide.classList.toggle('active', ativo);
        slide.setAttribute('aria-hidden', String(!ativo));
        const link = slide.querySelector('.inicio-banner-link');
        if (link) link.tabIndex = ativo ? 0 : -1;
    });
    dots.forEach((dot, i) => {
        const ativo = i === currentSlide;
        dot.classList.toggle('active', ativo);
        dot.setAttribute('aria-pressed', String(ativo));
    });
}
function stopAutoPlay() {
    clearInterval(slideInterval);
    slideInterval = undefined;
}
function startAutoPlay() {
    stopAutoPlay();
    if (slides.length > 1 && !document.hidden && !reduzMovimento.matches)
        slideInterval = setInterval(() => showSlide(currentSlide + 1), 5000);
}
if (carousel && prevBtn && nextBtn && slides.length && slides.length === dots.length) {
    showSlide(0);
    prevBtn.addEventListener('click', () => { showSlide(currentSlide - 1); startAutoPlay(); });
    nextBtn.addEventListener('click', () => { showSlide(currentSlide + 1); startAutoPlay(); });
    dots.forEach((dot, i) => {
        dot.addEventListener('click', () => { showSlide(i); startAutoPlay(); });
    });
    carousel.addEventListener('mouseenter', stopAutoPlay);
    carousel.addEventListener('mouseleave', startAutoPlay);
    carousel.addEventListener('focusin', stopAutoPlay);
    carousel.addEventListener('focusout', e => {
        if (!carousel.contains(e.relatedTarget)) startAutoPlay();
    });
    document.addEventListener('visibilitychange', () => document.hidden ? stopAutoPlay() : startAutoPlay());
    if (reduzMovimento.addEventListener) reduzMovimento.addEventListener('change', startAutoPlay);
    
      // Deslizar horizontalmente sobre a imagem; rolagem vertical continua livre.
      (() => {
        const area = carousel.querySelector('.inicio-slides');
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
          showSlide(currentSlide + (dx < 0 ? 1 : -1));
          startAutoPlay();
        }, { passive: true });
      })();
startAutoPlay();
}

/* ==========================
   MENU MOBILE
========================== */

const menuToggle = document.querySelector('.menu-mobile-toggle');

const menuPrincipal = document.getElementById('menu-principal');

function fecharMenu() {

    menuPrincipal.classList.remove('is-open');

    menuToggle.setAttribute('aria-expanded', 'false');

    menuToggle.setAttribute('aria-label', 'Abrir menu');
}

menuToggle.addEventListener('click', () => {

    const aberto = menuPrincipal.classList.toggle('is-open');

    menuToggle.setAttribute('aria-expanded', String(aberto));

    menuToggle.setAttribute(
        'aria-label',
        aberto ? 'Fechar menu' : 'Abrir menu'
    );

});

menuPrincipal.addEventListener('click', (e) => {

    if (e.target.closest('a')) {
        fecharMenu();
    }

});

document.addEventListener('keydown', (e) => {

    if (e.key === 'Escape') {
        fecharMenu();
    }

});


