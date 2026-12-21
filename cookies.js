/* EAO - preferências de cookies: infraestrutura preliminar. Sem carregamento automático de serviços opcionais. */
(()=>{'use strict';
const KEY='eao-cookie-consent-v1';
function getChoice(){try{const x=JSON.parse(localStorage.getItem(KEY)||'null');return x&&x.version===1?x:null}catch{return null}}
function saveChoice(optional){try{localStorage.setItem(KEY,JSON.stringify({version:1,optional:!!optional,updated:new Date().toISOString()}))}catch{};window.dispatchEvent(new CustomEvent('eao:consentimento',{detail:{optional:!!optional}}));render()}
function el(tag,cls,text){const n=document.createElement(tag);if(cls)n.className=cls;if(text)n.textContent=text;return n}
function render(){document.querySelectorAll('.eao-cookie-aviso').forEach(x=>x.remove());if(getChoice())return;
const box=el('section','eao-cookie-aviso');box.setAttribute('aria-label','Preferências de cookies');const p=el('p','', 'A EAO utiliza tecnologias necessárias e recursos opcionais de terceiros. Escolha como deseja prosseguir.');box.append(p);
const actions=el('div','eao-cookie-acoes');for(const [label,choice] of [['Aceitar opcionais',true],['Rejeitar opcionais',false]]){const b=el('button','eao-cookie-botao',label);b.type='button';b.addEventListener('click',()=>saveChoice(choice));actions.append(b)}
const customize=el('button','eao-cookie-botao','Personalizar');customize.type='button';customize.addEventListener('click',()=>{box.querySelector('.eao-cookie-detalhes')?.remove();const detail=el('div','eao-cookie-detalhes');const label=el('label','','Permitir recursos opcionais de terceiros');const input=document.createElement('input');input.type='checkbox';label.prepend(input);detail.append(label);const save=el('button','eao-cookie-botao','Salvar preferências');save.type='button';save.addEventListener('click',()=>saveChoice(input.checked));detail.append(save);box.append(detail)});actions.append(customize);box.append(actions);
const links=el('p','eao-cookie-links');for(const [text,url] of [['Política de Cookies','politica-de-cookies.html'],['Política de Privacidade','politica-de-privacidade.html']]){const a=el('a','',text);a.href=url;links.append(a,'  ')}box.append(links);document.body.append(box)}
function videoGate(){document.querySelectorAll('.eao-video-consentimento').forEach(holder=>{
  if(holder.querySelector('iframe'))return;
  const choice=getChoice();if(!choice?.optional)return;
  const src=holder.dataset.videoSrc;
  if(!src || !/^https:\/\/www\.youtube\.com\/embed\//.test(src))return;
  const frame=document.createElement('iframe');frame.src=src;frame.title='Vídeo institucional EAO Agropecuária';frame.loading='lazy';frame.allow='accelerometer; autoplay; encrypted-media; gyroscope; picture-in-picture';frame.allowFullscreen=true;frame.referrerPolicy='strict-origin-when-cross-origin';holder.replaceChildren(frame);
})}
window.addEventListener('eao:consentimento',videoGate);
document.addEventListener('DOMContentLoaded',()=>{render();videoGate();document.querySelectorAll('.eao-video-autorizar').forEach(b=>b.addEventListener('click',()=>saveChoice(true)));const footer=document.querySelector('footer');if(footer&&!footer.querySelector('.eao-cookie-reabrir')){const b=el('button','eao-cookie-reabrir','Preferências de cookies');b.type='button';b.addEventListener('click',()=>{try{localStorage.removeItem(KEY)}catch{};location.reload()});footer.append(b)}});
})();
