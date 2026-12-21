/* A tradução é oferecida pelo navegador; este seletor não traduz o site. */
(()=>{'use strict';
const root=document.querySelector('.eao-idiomas');if(!root)return;
const toggle=root.querySelector('.eao-idiomas-abrir');const menu=root.querySelector('.eao-idiomas-opcoes');const notice=root.querySelector('.eao-idiomas-instrucao');
function close(){menu.hidden=true;toggle.setAttribute('aria-expanded','false')}
toggle.addEventListener('click',()=>{notice.hidden=true;const open=menu.hidden;menu.hidden=!open;toggle.setAttribute('aria-expanded',String(open))});
menu.querySelectorAll('button').forEach(button=>button.addEventListener('click',()=>{
 const lang=button.dataset.idioma;close();
 notice.textContent=lang==='pt'?'O conteúdo original da EAO está em português. Se a página foi traduzida, escolha “Mostrar original” no tradutor do navegador.':lang==='en'?'To translate this page into English, use the Translate option in your browser menu or address bar.':'Para traducir esta página al español, use la opción Traducir del menú o de la barra de direcciones del navegador.';
 notice.hidden=false;
}));
document.addEventListener('click',e=>{if(!root.contains(e.target)){close();notice.hidden=true}});
document.addEventListener('keydown',e=>{if(e.key==='Escape'){close();notice.hidden=true;toggle.focus()}});
})();
