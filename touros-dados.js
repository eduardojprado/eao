/* EAO Agropecuaria - leitura automatica da planilha publica a cada abertura.
   Arquivo: docs/touros_de_central.xlsx; fotos: imagens/tourosdecentral/REGISTRO.jpg
   SheetJS distribuido separadamente e carregado antes deste script. */
(() => {
  'use strict';
  const URL_PLANILHA = 'docs/touros_de_central.xlsx';
  const PASTA_FOTOS = 'imagens/tourosdecentral/';
  const el = (tag, cls, text) => {
    const x = document.createElement(tag);
    if (cls) x.className = cls;
    if (text !== undefined && text !== null) x.textContent = String(text);
    return x;
  };
  const limpo = (v) => v === null || v === undefined ? '' : String(v).trim();
  const numero = (v) => {
    if (v === '' || v === null || v === undefined || v === '-') return null;
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    let s = limpo(v).replace(/\s|%/g, '');
    if (s.includes(',') && s.includes('.')) s = s.replace(/\./g, '').replace(',', '.');
    else if (s.includes(',')) s = s.replace(',', '.');
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  };
  const formatar = (v, casas = 2) => {
    const n = numero(v);
    return n === null ? '-' : n.toLocaleString('pt-BR', { minimumFractionDigits: casas, maximumFractionDigits: casas });
  };
  const separar = (v) => limpo(v) || '-';
    const percentualSemTop = (v) => { const n = numero(v); return n === null ? '-' : `${formatar(n, Number.isInteger(n) ? 0 : 1)}%`; };
  const valorPercentual = (v) => {
    const n = numero(v);
    return n === null ? '-' : `TOP ${formatar(n, Number.isInteger(n) ? 0 : 1)}%`;
  };
  const normalizarChave = (chave) => String(chave).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
  const get = (ob, chave) => {
    if (Object.prototype.hasOwnProperty.call(ob, chave)) return ob[chave] ?? '';
    const encontrada = Object.keys(ob).find(k => normalizarChave(k) === normalizarChave(chave));
    return encontrada === undefined ? '' : ob[encontrada] ?? '';
  };
  const registroValido = (r) => /^[A-Za-z0-9_-]{2,40}$/.test(r);

  function status(mensagem, erro = false) {
    const box = document.querySelector('#touros-estado');
    if (box) { box.textContent = mensagem; box.classList.toggle('touros-erro', erro); }
  }
  async function carregar() {
    if (!window.XLSX || typeof window.XLSX.read !== 'function') {
      throw new Error('Biblioteca de leitura Excel indisponível. Verifique a conexão.');
    }
    const resposta = await fetch(URL_PLANILHA, { cache: 'no-store' });
    if (!resposta.ok) throw new Error(`Não foi possível abrir ${URL_PLANILHA} (HTTP ${resposta.status}).`);
    const bytes = await resposta.arrayBuffer();
    const workbook = window.XLSX.read(bytes, { type: 'array', cellDates: false, cellText: true });
    const aba = workbook.Sheets['Planilha1'] || workbook.Sheets[workbook.SheetNames[0]];
    if (!aba) throw new Error('A planilha não possui nenhuma aba de dados.');
    const registros = window.XLSX.utils.sheet_to_json(aba, { defval: '', raw: false, dateNF: 'dd/mm/yyyy' });
    // Recupera URLs que estejam armazenadas como hyperlinks no Excel.
    const intervalo = window.XLSX.utils.decode_range(aba['!ref']);
    const cabecalhos = {};
    for (let col = intervalo.s.c; col <= intervalo.e.c; col++) {
      const cel = aba[window.XLSX.utils.encode_cell({r: intervalo.s.r, c: col})];
      if (cel) cabecalhos[normalizarChave(cel.v)] = col;
    }
    const colLink = cabecalhos['LINK CENTRAL'];
    if (colLink !== undefined) registros.forEach((linha, i) => {
      const cel = aba[window.XLSX.utils.encode_cell({r: intervalo.s.r + i + 1, c: colLink})];
      const valor = String(get(linha, 'LINK CENTRAL') || '').trim();
      if (!valor && cel?.l?.Target) linha['LINK CENTRAL'] = cel.l.Target;
    });
    if (!registros.length) throw new Error('A planilha está vazia.');
    const obrigatorias = ['ABCZ | REGISTRO', 'ABCZ | NOME', 'ABCZ | NASC'];
    for (const coluna of obrigatorias) {
      if (!(coluna in registros[0])) throw new Error(`Coluna obrigatória ausente: ${coluna}`);
    }
    // Os nomes e seus indicadores vêm da planilha atual. Nada é mantido permanentemente no navegador.
    const vistos = new Set();
    const animais = [];
    for (const registro of registros) {
      const id = limpo(get(registro, 'ABCZ | REGISTRO')).toUpperCase();
      if (!registroValido(id) || vistos.has(id)) continue;
      vistos.add(id);
      if (['M', 'MACHO'].includes(limpo(get(registro, 'ABCZ | SEXO')).toUpperCase())) animais.push({ id, dados: registro });
    }
    if (animais.length > 50) throw new Error('Foram encontrados mais de 50 animais. Revise a planilha.');
    return animais;
  }
  function imagem(animal, classe) {
    const img = el('img', classe);
    const id = animal.id;
    // O servidor diferencia maiusculas e minusculas: tentar variantes reais do nome.
    const nomes = [...new Set([
      `${id}.jpg`, `${id.toLowerCase()}.jpg`,
      `${id}.JPG`, `${id.toLowerCase()}.JPG`,
      `${id}.jpeg`, `${id.toLowerCase()}.jpeg`,
      `${id}.png`, `${id.toLowerCase()}.png`
    ])];
    let tentativa = 0;
    img.alt = `Fotografia de ${separar(get(animal.dados, 'ABCZ | NOME'))}`;
    img.loading = 'lazy';
    img.addEventListener('error', () => {
      tentativa += 1;
      if (tentativa < nomes.length) {
        img.src = `${PASTA_FOTOS}${nomes[tentativa]}`;
      } else {
        img.replaceWith(el('div', 'touros-sem-foto', '-'));
      }
    });
    img.src = `${PASTA_FOTOS}${nomes[0]}`;
    return img;
  }
  function detalheUrl(id) { return `ficha-touro.html?registro=${encodeURIComponent(id)}`; }
  function campoPai(label, valor) {
    const linha = el('div', 'touros-campo');
    const titulo = el('dt', '', label);
    const conteudo = el('dd', '', separar(valor));
    linha.append(titulo, conteudo);
    return linha;
  }
  function indicador(label, valor, top) {
    const card = el('div', 'touros-indicador');
    card.append(el('span', 'touros-indicador-rotulo', label), el('strong', 'touros-indicador-numero', formatar(valor)));
    if (top !== undefined) card.append(el('small', '', valorPercentual(top)));
    return card;
  }
  const PROGRAMAS = [
    {titulo: 'ANCP', src: 'imagens/logo_ancp.png', codigo: 'MGTe'},
    {titulo: 'Geneplus', src: 'imagens/logo_geneplus.png', codigo: 'IQG'},
    {titulo: 'PMGZ', src: 'imagens/logo_pmgz.png', codigo: 'iABCZ'}
  ];
  function logosAvaliacoes() {
    const faixa = el('div','touros-logos-avaliacoes');
    faixa.setAttribute('aria-label','Programas de avaliação genética');
    PROGRAMAS.forEach(programa => {
      const area = el('div','touros-logo-programa');
      const img = el('img','touros-logo-avaliacao');
      img.src = programa.src;
      img.alt = programa.titulo;
      img.loading = 'lazy';
      img.addEventListener('error', () => { area.textContent = programa.titulo; }, {once:true});
      area.append(img); faixa.append(area);
    });
    return faixa;
  }
  function caixaGenealogia(nome, rotulo, registro) {
    const caixa = el('div','touros-no-genealogia');
    if (rotulo) caixa.append(el('small','touros-no-rotulo',rotulo));
    caixa.append(el('strong','touros-no-nome',separar(nome)));
    if (registro) caixa.append(el('span','touros-no-registro',registro));
    return caixa;
  }
  function arvoreGenealogica(animal) {
    const ob = animal.dados;
    const area = el('div','touros-genealogia-visual');
    area.setAttribute('aria-label','Genealogia em três gerações');
    const col1=el('div','touros-geracao touros-geracao-animal');
    col1.append(caixaGenealogia(get(ob,'ABCZ | NOME'),'REPRODUTOR',animal.id));
    const col2=el('div','touros-geracao touros-geracao-pais');
    col2.append(caixaGenealogia(get(ob,'ABCZ | PAI'),'PAI'), caixaGenealogia(get(ob,'ABCZ | MÃE'),'MÃE'));
    const col3=el('div','touros-geracao touros-geracao-avos');
    [['ABCZ | AVÔ PATERNO','AVÔ PATERNO'],['ABCZ | AVÓ PATERNA','AVÓ PATERNA'],
      ['ABCZ | AVÔ MATERNO','AVÔ MATERNO'],['ABCZ | AVÓ MATERNA','AVÓ MATERNA']]
      .forEach(([chave,rotulo])=>col3.append(caixaGenealogia(get(ob,chave),rotulo)));
    area.append(col1,col2,col3);
    // As conexoes sao medidas nas bordas reais das celulas. Nao ha linhas CSS superpostas.
    conectarGenealogia(area);
    return area;
  }
  function conectarGenealogia(area) {
    const svgNS = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(svgNS, 'svg');
    svg.setAttribute('class', 'touros-conexoes');
    svg.setAttribute('aria-hidden', 'true');
    area.append(svg);
    const celulas = () => [...area.querySelectorAll('.touros-geracao .touros-no-genealogia')];
    let agendado = false;
    function desenhar() {
      agendado = false;
      svg.replaceChildren();
      if (!document.contains(area) || window.matchMedia('(max-width:760px)').matches) return;
      const nodes = celulas();
      if (nodes.length !== 7 || !area.clientWidth) return;
      const bounds = area.getBoundingClientRect();
      const posicionar = n => {
        const r=n.getBoundingClientRect();
        return { esquerda:r.left-bounds.left, direita:r.right-bounds.left,
          centro:r.top-bounds.top+r.height/2 };
      };
      const p=nodes.map(posicionar);
      svg.setAttribute('viewBox', `0 0 ${bounds.width} ${bounds.height}`);
      svg.setAttribute('preserveAspectRatio','none');
      const linhas=[];
      function ramo(origem, destinos) {
        const x0=origem.direita, x1=Math.min(...destinos.map(d=>d.esquerda));
        const tronco=(x0+x1)/2;
        if (!(x1 > x0)) return;
        // Segmentos terminam exatamente na linha vertical e nas bordas dos cartoes.
        linhas.push(`M${x0} ${origem.centro} H${tronco}`);
        for (const destino of destinos) linhas.push(`M${tronco} ${destino.centro} H${destino.esquerda}`);
        linhas.push(`M${tronco} ${Math.min(...destinos.map(d=>d.centro))} V${Math.max(...destinos.map(d=>d.centro))}`);
      }
      ramo(p[0],[p[1],p[2]]);
      ramo(p[1],[p[3],p[4]]);
      ramo(p[2],[p[5],p[6]]);
      const path=document.createElementNS(svgNS,'path');
      path.setAttribute('d',linhas.join(' '));
      path.setAttribute('fill','none');
      path.setAttribute('stroke','#9fb9d0');
      path.setAttribute('stroke-width','1.5');
      path.setAttribute('stroke-linejoin','miter');
      path.setAttribute('stroke-linecap','butt');
      svg.append(path);
    }
    const reagendar=()=>{ if(!agendado) {agendado=true; requestAnimationFrame(desenhar);} };
    const observer=new ResizeObserver(reagendar);
    observer.observe(area);
    area.querySelectorAll('.touros-geracao').forEach(n=>observer.observe(n));
    window.addEventListener('resize',reagendar,{passive:true});
    reagendar();
  }
  function construirCard(animal, programa, categoria, caracteristica) {
    const ob = animal.dados;
    const card = el('article', 'touros-card');
    const linkFoto = el('a', 'touros-foto-link');
    linkFoto.href = detalheUrl(animal.id);
    linkFoto.append(imagem(animal, 'touros-foto'));
    const corpo = el('div', 'touros-card-corpo');
    corpo.append(el('span', 'touros-registro', animal.id), el('h2', '', separar(get(ob, 'ABCZ | NOME'))));
    corpo.append(el('p', 'touros-pequeno', `Nascimento: ${separar(get(ob, 'ABCZ | NASC'))}`));
    const parentes = el('dl', 'touros-card-parentes');
    [['PAI', 'ABCZ | PAI'], ['MÃE', 'ABCZ | MÃE'], ['AVÔ MATERNO', 'ABCZ | AVÔ MATERNO']].forEach(([titulo, coluna]) => {
      const campo = el('div', 'touros-card-parente');
      campo.append(el('dt', '', titulo), el('dd', '', separar(get(ob, coluna))));
      parentes.append(campo);
    });
    corpo.append(parentes);
    const indicadores = el('div', 'touros-indicadores touros-indicadores-card');
    indicadores.append(
      indicador('MGTe', get(ob, 'ANCP | MGTe'), get(ob, 'ANCP | TOP_MGTe')),
      indicador('IQG', get(ob, 'GENEPLUS | IQGg'), get(ob, 'GENEPLUS | Pt IQGg Básico')),
      indicador('iABCZ', get(ob, 'ABCZ | iABCZg'), get(ob, 'ABCZ | P %'))
    );
    corpo.append(logosAvaliacoes(), indicadores);
      if (categoria && programa !== 'nome' && FILTROS_TECNICOS[categoria]) {
        const siglas = FILTROS_TECNICOS[categoria].campos[programa] || [];
        if (siglas.length) {
          const tabela = el('div', 'touros-card-deps-tabela');
          tabela.style.gridTemplateColumns = `42px repeat(${siglas.length}, minmax(0,1fr))`;
          const legenda = el('div', 'touros-card-deps-coluna touros-card-deps-legenda');
          ['','Valor','AC','TOP %'].forEach(t => legenda.append(el('span', '', t)));
          tabela.append(legenda);
          siglas.forEach(sigla => {
            const coluna = el('div', 'touros-card-deps-coluna');
            if (sigla === caracteristica) coluna.classList.add('ativo');
            const prefixo = PREFIXO[programa];
            const chaveValor = prefixo + sigla;
            const chaveAC = programa === 'mgte' ? prefixo + 'ACC_' + sigla : programa === 'iqg' ? prefixo + 'Acc - ' + sigla : prefixo + 'AC % - ' + sigla;
            const chaveTOP = programa === 'mgte' ? prefixo + 'TOP_' + sigla : programa === 'iqg' ? prefixo + 'Pt - ' + sigla : prefixo + 'P % - ' + sigla;
            coluna.append(el('strong', '', sigla), el('span', '', formatar(get(ob, chaveValor))), el('span', '', formatar(get(ob, chaveAC), 0)), el('span', '', percentualSemTop(get(ob, chaveTOP))));
            tabela.append(coluna);
          });
          corpo.append(tabela);
        }
      }
    const botao = el('a', 'touros-botao', 'VER FICHA COMPLETA');
    botao.href = detalheUrl(animal.id);
    corpo.append(botao);
    card.append(linkFoto, corpo);
    return card;
  }
  const FILTROS_TECNICOS = {
    fertilidade: { nome: 'Fertilidade / Precocidade Sexual', campos: {
      mgte: ['D3P','DIPP','DSTAY','DPE365','DPE450'],
      iqg: ['IPP','HP/STAY','PES'],
      iabcz: ['STAY','IPP','PE-365'] } },
    materna: { nome: 'Habilidade Materna', campos: {
      mgte: ['MP120','MP210'], iqg: ['TMM - P120','TMD - PD'], iabcz: ['PM-EM'] } },
    crescimento: { nome: 'Crescimento', campos: {
      mgte: ['DP210','DP450'], iqg: ['PD','PS'], iabcz: ['PA-ED','PS-ED'] } },
    carcaca: { nome: 'Carcaça', campos: {
      mgte: ['DAOL','DACAB'], iqg: ['AOL','EGS'], iabcz: ['AOL','ACAB'] } }
  };
  const PREFIXO = {mgte:'ANCP | ', iqg:'GENEPLUS | ', iabcz:'ABCZ | '};
  function ordenar(animais, criterio, campoTecnico) {
    const list = [...animais];
    const principal = {mgte:'ANCP | MGTe',iqg:'GENEPLUS | IQGg',iabcz:'ABCZ | iABCZg'};
    const chave = campoTecnico ? PREFIXO[criterio] + campoTecnico : principal[criterio];
    if (chave) list.sort((a,b) => {
      const va=numero(get(a.dados,chave)), vb=numero(get(b.dados,chave));
      if (va === null && vb === null) return 0;
      if (va === null) return 1;
      if (vb === null) return -1;
      return vb-va;
    });
    else list.sort((a,b) => separar(get(a.dados,'ABCZ | NOME')).localeCompare(separar(get(b.dados,'ABCZ | NOME')),'pt-BR'));
    return list;
  }
  function montarCatalogo(animais) {
    const grade=document.querySelector('#touros-grade');
    const busca=document.querySelector('#touros-busca');
    const seletor=document.querySelector('#touros-ordenacao');
    const contagem=document.querySelector('#touros-contagem');
    if (!grade || !busca || !seletor) return;
    const caixa=seletor.closest('.touros-filtros');
    const labelOrdenacao=seletor.closest('label');
    const painel=el('div','touros-filtros-novos');
    const barra=el('div','touros-ordenacao-icones');
    const opcoes=[['nome','Ordem alfabética','imagens/ordemalfabetica.png'],['mgte','ANCP','imagens/logo_ancp.png'],['iqg','Geneplus','imagens/logo_geneplus.png'],['iabcz','PMGZ','imagens/logo_pmgz.png']];
    let programa=['mgte','iqg','iabcz'].includes(seletor.value)?seletor.value:'nome';
    let categoria=''; let caracteristica='';
    const botoes=new Map();
    opcoes.forEach(([id,nome,src])=>{
      const botao=el('button','touros-ordem-icone');botao.type='button';botao.title=nome;botao.setAttribute('aria-label',nome);
      const imagem=el('img');imagem.src=src;imagem.alt=nome;
      imagem.addEventListener('error',()=>{imagem.replaceWith(el('span','',nome));},{once:true});
      botao.append(imagem);botao.addEventListener('click',()=>{programa=id;categoria='';caracteristica='';atualizar();});
      botoes.set(id,botao);barra.append(botao);
    });
    const titulo=el('span','touros-ordenacao-titulo','Ordenar por');
    const grupo=el('div','touros-filtros-categorias');
    const escolha=el('div','touros-filtro-escolha');
    const aviso=el('p','touros-filtros-aviso');
    Object.entries(FILTROS_TECNICOS).forEach(([id,config])=>{
      const botao=el('button','touros-filtro-categoria',config.nome);botao.type='button';
      botao.addEventListener('click',()=>{if(programa==='nome')return;categoria=categoria===id?'':id;caracteristica='';atualizar();});
      botao.dataset.categoria=id;grupo.append(botao);
    });
    painel.append(titulo,barra,grupo,escolha);
    caixa.append(painel);
    if (labelOrdenacao) labelOrdenacao.hidden = true;
    function renderizar(){
      const termo=busca.value.trim().toLocaleLowerCase('pt-BR');
      const lista=ordenar(animais.filter(a=>`${get(a.dados,'ABCZ | NOME')} ${a.id} ${get(a.dados,'CENTRAL')} ${get(a.dados,'GENEPLUS | Central(is)')}`.toLocaleLowerCase('pt-BR').includes(termo)),programa,caracteristica);
      grade.replaceChildren(...lista.map(a => construirCard(a, programa, categoria, caracteristica)));
      if(!lista.length)grade.append(el('p','touros-vazio','Nenhum reprodutor corresponde à pesquisa.'));
      if(contagem)contagem.textContent=`${lista.length} de ${animais.length} reprodutores`;
    }
    function atualizar(){
      botoes.forEach((b,id)=>{b.classList.toggle('ativo',id===programa);b.setAttribute('aria-pressed',String(id===programa));});
      grupo.querySelectorAll('button').forEach(b=>{b.disabled=programa==='nome';b.classList.toggle('ativo',b.dataset.categoria===categoria);});
      escolha.replaceChildren();
      if(categoria && programa!=='nome'){
        const campos=FILTROS_TECNICOS[categoria].campos[programa];
        escolha.append(el('strong','',`Ordenar por ${FILTROS_TECNICOS[categoria].nome}:`));
        campos.forEach(c=>{const botao=el('button','touros-filtro-caracteristica',c);botao.type='button';botao.classList.toggle('ativo',c===caracteristica);botao.addEventListener('click',()=>{caracteristica=c===caracteristica?'':c;atualizar();});escolha.append(botao);});
      }
      aviso.textContent=programa==='nome'?'Selecione ANCP, Geneplus ou PMGZ para habilitar os filtros técnicos.':categoria?'Os animais são ordenados pelo valor da característica selecionada.':'Selecione um filtro técnico para refinar a ordenação.';
      seletor.value=programa==='nome'?'nome':programa;
      renderizar();
    }
    busca.addEventListener('input',renderizar);
    atualizar();
    status('');
  }
  function secaoTitulo(pai, titulo) {
    const secao = el('section', 'touros-ficha-bloco');
    secao.append(el('h2', '', titulo));
    pai.append(secao);
    return secao;
  }
  function tabelaDep(pai, programa, ob, configuracoes) {
    const secao = secaoTitulo(pai, `Avaliações ${programa}`);
    const cabecalho = secao.querySelector('h2');
    const programaLogo = {
      PMGZ: ['imagens/logo_pmgz.png', 'PMGZ'],
      ANCP: ['imagens/logo_ancp.png', 'ANCP'],
      Geneplus: ['imagens/logo_geneplus.png', 'Geneplus']
    }[programa];
    if (cabecalho && programaLogo) {
      cabecalho.classList.add('touros-titulo-avaliacao');
      const logo = el('img', 'touros-titulo-logo');
      logo.src = programaLogo[0];
      logo.alt = `Logotipo ${programaLogo[1]}`;
      logo.addEventListener('error', () => logo.remove(), {once:true});
      cabecalho.prepend(logo);
    }
    const lista = configuracoes;
    const rotulos = ['Valor', 'AC', 'TOP %', ...(programa === 'PMGZ' ? ['DECA'] : [])];
    const painel = el('div', 'touros-deps-painel');
    let ultimaQuantidade = 0;
    function tamanhoGrupo() {
      const largura = window.innerWidth;
      return 10; // Dez caracteristicas por grupo em qualquer largura
    }
    function montarGrupos() {
      const quantidade = tamanhoGrupo();
      if (quantidade === ultimaQuantidade) return;
      ultimaQuantidade = quantidade;
      painel.replaceChildren();
    for (let inicio = 0; inicio < lista.length; inicio += quantidade) {
      const grupo = el('div', 'touros-deps-linha-grupo');
      const grade = el('div', 'touros-deps-grade');
      grade.classList.add(`touros-deps-q${quantidade}`);
      const colunaRotulos = el('div', 'touros-dep-card touros-dep-legenda');
      colunaRotulos.append(el('span', 'touros-dep-nome', ' '));
      for (const rotulo of rotulos) colunaRotulos.append(el('span', 'touros-dep-valor', rotulo));
      grade.append(colunaRotulos);
      for (const [sigla, valor, ac, top, deca] of lista.slice(inicio, inicio + quantidade)) {
        const cartao = el('article', 'touros-dep-card touros-dep-coluna');
        cartao.append(el('h3', 'touros-dep-nome', sigla));
        const valores = [formatar(get(ob, valor)),
          ac ? formatar(get(ob, ac), 0) : '-',
          top ? percentualSemTop(get(ob, top)) : '-'];
        if (programa === 'PMGZ') valores.push(deca ? separar(get(ob, deca)) : '-');
        valores.forEach((valorLinha, indiceLinha) => {
          const celula = el('span', 'touros-dep-valor', valorLinha);
          if (indiceLinha === 2 && top) {
            const bruto = String(get(ob, top) ?? '').trim().replace(/^TOP\s*/i, '').replace(/%/g, '').replace(/\s/g, '');
            const n = Number(bruto.replace(',', '.'));
            if (bruto && Number.isFinite(n) && n >= 0 && n <= 2) celula.classList.add('touros-dep-top-destaque');
          }
          cartao.append(celula);
        });
        grade.append(cartao);
      }
      grupo.append(grade); painel.append(grupo);
    }
    }
    montarGrupos();
    window.addEventListener('resize', montarGrupos, {passive:true});
    secao.append(painel);
  }
  function configuracoesABCZ() {
    return [['iABCZ', 'ABCZ | iABCZg', '', 'ABCZ | P %', ''], ...['PN-ED','PD-ED','PA-ED','PS-ED','PM-EM','IPP','STAY','PE-365','PSN','AOL','ACAB','MAR','E','P','M'].map(k => [k, `ABCZ | ${k}`, `ABCZ | AC % - ${k}`, `ABCZ | P % - ${k}`, `ABCZ | DECA - ${k}`])];
  }
  function configuracoesANCP() {
    return [['MGTe', 'ANCP | MGTe', '', 'ANCP | TOP_MGTe'], ...['D3P','DIPP','DPE365','DPE450','DIPM','DPG','DPN','MFPP','DFPP','DSTAY','DSTAY54','MP120','MP210','MTP210','DP120','DP210','DP365','DP450','DPA','DPAC','DCAR','DIMS','DGPR','DAOL','DACAB','DMAR','DMAC','DES','DPS','DMS','DFRAME','MGTe_CR','MGTe_RE','MGTe_CO','MGTe_F1'].map(k => [k,`ANCP | ${k}`,`ANCP | ACC_${k}`,`ANCP | TOP_${k}`])];
  }
  function configuracoesGeneplus() {
    return [['IQG', 'GENEPLUS | IQGg', '', 'GENEPLUS | Pt IQGg Básico'], ...['PN','P120','TMM - P120','PD','TMD - PD','PS','GPD','CFD','CFS','HP/STAY','PES','IPP','PP30','RD','AOL','EGS','MAR','CAR'].map(k => [k,`GENEPLUS | ${k}`,`GENEPLUS | Acc - ${k}`,`GENEPLUS | Pt - ${k}`])];
  }
  function montarFicha(animais) {
    const destino = document.querySelector('#touros-ficha-conteudo');
    if (!destino) return;
    const registro = limpo(new URLSearchParams(location.search).get('registro')).toUpperCase();
    if (!registroValido(registro)) throw new Error('Registro inválido ou não informado.');
    const animal = animais.find(a => a.id === registro);
    if (!animal) throw new Error('Este registro não consta da planilha atual.');
    const ob = animal.dados;
    document.title = `${separar(get(ob, 'ABCZ | NOME'))} | Touros de Central EAO`;
    document.querySelectorAll('.touros-migalhas').forEach(n => n.remove());
    const voltar = el('a', 'touros-voltar-topo', '← VOLTAR AO CATÁLOGO');
    voltar.href = 'touros.html';
    destino.append(voltar);
    const inicial = el('section', 'touros-ficha-topo');
    const foto = el('div', 'touros-ficha-foto');foto.append(imagem(animal, 'touros-foto'));
    const corpo = el('div');
    corpo.append(el('span', 'touros-registro', animal.id),el('h1', '', separar(get(ob, 'ABCZ | NOME'))));
    const descricao = el('dl', 'touros-dados-basicos');
    [['Registro',animal.id],['Nascimento',get(ob,'ABCZ | NASC')],['Raça',get(ob,'ANCP | Raça')]].forEach(([k,v])=>descricao.append(campoPai(k,v)));
    const central = limpo(get(ob, 'CENTRAL'));
    const linkCentral = limpo(get(ob, 'LINK CENTRAL'));
    const campoCentral = campoPai('Central', '-');
    const valorCentral = campoCentral.querySelector('dd');
    if (central) {
      const nomes = { SEMEX:'logosemex.jpg', CRVLAGOA:'logocrvlagoa.jpg', ALTA:'logoalta.jpg', GENEX:'logogenex.jpg' };
      const chave = central.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z0-9]/g,'');
      const logo = el('img', 'touros-central-logo-campo');
      logo.src = `imagens/${nomes[chave] || `logo${chave.toLowerCase()}.jpg`}`;
      logo.alt = central;
      const fallback = el('span', '', central);
      let destinoLogo = valorCentral;
      try {
        const url = new URL(linkCentral);
        if (['https:', 'http:'].includes(url.protocol)) {
          const link = el('a', 'touros-central-hiperlink');
          link.href = url.href;
          link.target = '_blank';
          link.rel = 'noopener noreferrer';
          valorCentral.replaceChildren(link);
          destinoLogo = link;
        } else valorCentral.replaceChildren();
      } catch (_) { valorCentral.replaceChildren(); }
      logo.addEventListener('error', () => logo.replaceWith(fallback), {once:true});
      destinoLogo.append(logo);
      if (destinoLogo.tagName === 'A') {
        const aviso = el('small', 'touros-central-observacao', 'Clique no logo para acessar os dados da central.');
        valorCentral.prepend(aviso);
      }
    }
    descricao.append(campoCentral);
    corpo.append(descricao);
    const ind = el('div', 'touros-indicadores');
    ind.append(indicador('MGTe',get(ob,'ANCP | MGTe'),get(ob,'ANCP | TOP_MGTe')),
      indicador('IQG',get(ob,'GENEPLUS | IQGg'),get(ob,'GENEPLUS | Pt IQGg Básico')),
      indicador('iABCZ',get(ob,'ABCZ | iABCZg'),get(ob,'ABCZ | P %')));
    corpo.append(logosAvaliacoes(), ind);
    inicial.append(foto,corpo);destino.append(inicial);
    const genealogia = secaoTitulo(destino, 'Genealogia');
    genealogia.append(arvoreGenealogica(animal));
    tabelaDep(destino,'ANCP',ob,configuracoesANCP());
    tabelaDep(destino,'Geneplus',ob,configuracoesGeneplus());
    tabelaDep(destino,'PMGZ',ob,configuracoesABCZ());
    status('');
  }
  document.addEventListener('DOMContentLoaded', async () => {
    if (!document.querySelector('#touros-grade') && !document.querySelector('#touros-ficha-conteudo')) return;
    status('');
    try {
      const animais = await carregar();
      if (document.querySelector('#touros-grade')) montarCatalogo(animais);
      if (document.querySelector('#touros-ficha-conteudo')) montarFicha(animais);
    } catch (erro) {
      console.error('EAO Touros:',erro);
      status(`Não foi possível carregar os dados: ${erro.message}`,true);
    }
  });
})();
