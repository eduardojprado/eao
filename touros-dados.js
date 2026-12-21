/* EAO Agropecuaria - leitura automatica da planilha publica a cada abertura.
   Arquivo: docs/touros_de_central.xlsx; fotos: imagens/tourosdecentral/REGISTRO.jpg
   SheetJS distribuido separadamente e carregado antes deste script. */
(() => {
  'use strict';
  const URL_PLANILHA = 'docs/touros_de_central.xlsx';
  const PASTA_FOTOS = 'imagens/tourosdecentral/';
  let listaImpressao = [];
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
    // Datas: usar o valor real da celula, nunca sua mascara visual (m/d/yy ou d/m/yy).
    const colNascimento = cabecalhos['ABCZ | NASC'];
    if (colNascimento !== undefined) registros.forEach((linha, i) => {
      const cel = aba[window.XLSX.utils.encode_cell({ r: intervalo.s.r + i + 1, c: colNascimento })];
      if (!cel) return;
      let partes = null;
      if (typeof cel.v === 'number' && Number.isFinite(cel.v)) {
        partes = window.XLSX.SSF.parse_date_code(cel.v, { date1904: !!workbook.Workbook?.WBProps?.date1904 });
      } else if (cel.v instanceof Date && !Number.isNaN(cel.v.getTime())) {
        partes = { y: cel.v.getUTCFullYear(), m: cel.v.getUTCMonth() + 1, d: cel.v.getUTCDate() };
      } else if (typeof cel.v === 'string') {
        const m = cel.v.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
        if (m) partes = { d: Number(m[1]), m: Number(m[2]), y: Number(m[3]) };
      }
      if (partes && partes.y >= 1900 && partes.m >= 1 && partes.m <= 12 && partes.d >= 1 && partes.d <= 31) {
        linha['ABCZ | NASC'] = `${String(partes.d).padStart(2, '0')}/${String(partes.m).padStart(2, '0')}/${partes.y}`;
      }
    });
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
  function identificacaoCampos(serie, rgd, rgn) {
    const limpar = v => String(v == null ? '' : v).trim();
    const [s, d, n] = [serie, rgd, rgn].map(limpar);
    const valido = v => v && v !== '-';
    const partes = [];
    if (valido(s)) partes.push(s);
    if (valido(d) && (!valido(s) || d.toUpperCase() !== s.toUpperCase())) {
      const resto = valido(s) && d.toUpperCase().startsWith(s.toUpperCase() + ' ')
        ? d.slice(s.length).trim() : d;
      if (resto) partes.push(resto);
    }
    if (valido(n) && !partes.some(v => v.toUpperCase() === n.toUpperCase())) partes.push(n);
    return partes.join(' - ');
  }
  function identificacaoAncestral(ob, parentesco) {
    const normalizar = v => String(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z0-9]+/g,' ').trim();
    const papel = normalizar(parentesco);
    const candidatos = Object.entries(ob).filter(([chave]) => {
      const k = normalizar(chave);
      return k.includes(papel) && /\b(SERIE|RGD|RGN)\b/.test(k);
    });
    const campo = tipo => {
      const item = candidatos.find(([chave]) => new RegExp('\\b' + tipo + '\\b').test(normalizar(chave)));
      return item ? separar(item[1]) : '';
    };
    return identificacaoCampos(campo('SERIE'), campo('RGD'), campo('RGN'));
  }
  function identificacaoReprodutor(ob, animal) {
    const serie = get(ob, 'ABCZ | SERIE / RGD') || get(ob, 'ABCZ | SERIE') || '';
    const rgd = get(ob, 'ABCZ | RGD') || '';
    const rgn = get(ob, 'ABCZ | RGN') || '';
    const id = identificacaoCampos(serie, rgd, rgn);
    return id || animal.id;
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
    col1.append(caixaGenealogia(get(ob,'ABCZ | NOME'),'REPRODUTOR',identificacaoReprodutor(ob,animal)));
    const col2=el('div','touros-geracao touros-geracao-pais');
    col2.append(caixaGenealogia(get(ob,'ABCZ | PAI'),'PAI',identificacaoAncestral(ob,'PAI')), caixaGenealogia(get(ob,'ABCZ | MÃE'),'MÃE',identificacaoAncestral(ob,'MÃE')));
    const col3=el('div','touros-geracao touros-geracao-avos');
    [['ABCZ | AVÔ PATERNO','AVÔ PATERNO'],['ABCZ | AVÓ PATERNA','AVÓ PATERNA'],
      ['ABCZ | AVÔ MATERNO','AVÔ MATERNO'],['ABCZ | AVÓ MATERNA','AVÓ MATERNA']]
      .forEach(([chave,rotulo])=>col3.append(caixaGenealogia(get(ob,chave),rotulo,identificacaoAncestral(ob,rotulo))));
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
  // Os nomes das colunas são mantidos exatamente como na planilha.
  function camposAvaliacao(programa, sigla) {
    if (programa === 'mgte') return [
      ['Valor', `ANCP | ${sigla}`, 'numero'],
      ['ACC', `ANCP | ACC_${sigla}`, 'inteiro'],
      ['TOP', `ANCP | TOP_${sigla}`, 'percentual']];
    if (programa === 'iqg') {
      if (sigla === 'TMM - P120') return [
        ['Valor', 'GENEPLUS | TMM - P120', 'numero'],
        ['ACC', '', 'inteiro'],
        ['TOP', 'GENEPLUS | TMM Pt - P120', 'percentual'],
        ['Classe', 'GENEPLUS | TMM Classe - P120', 'texto']];
      if (sigla === 'TMD - PD') return [
        ['Valor', 'GENEPLUS | TMD - PD', 'numero'],
        ['ACC', '', 'inteiro'],
        ['TOP', 'GENEPLUS | TMD Pt - PD', 'percentual'],
        ['Classe', 'GENEPLUS | TMD Classe - PD', 'texto']];
      if (sigla === 'IQG') return [
        ['Valor', 'GENEPLUS | IQGg', 'numero'],
        ['ACC', '', 'inteiro'],
        ['TOP', 'GENEPLUS | Pt IQGg Básico', 'percentual'],
        ['Classe', 'GENEPLUS | Classe IQGg', 'texto']];
      return [['Valor', `GENEPLUS | ${sigla}`, 'numero'],
        ['ACC', `GENEPLUS | Acc - ${sigla}`, 'inteiro'],
        ['TOP', `GENEPLUS | Pt - ${sigla}`, 'percentual'],
        ['Classe', `GENEPLUS | Classe - ${sigla}`, 'texto']];
    }
    if (sigla === 'iABCZ') return [
      ['Valor', 'ABCZ | iABCZg', 'numero'],
      ['AC%', '', 'inteiro'],
      ['DECA', 'ABCZ | DECA', 'texto'],
      ['P%', 'ABCZ | P %', 'percentual']];
    return [['Valor', `ABCZ | ${sigla}`, 'numero'],
      ['AC%', `ABCZ | AC % - ${sigla}`, 'inteiro'],
      ['DECA', `ABCZ | DECA - ${sigla}`, 'texto'],
      ['P%', `ABCZ | P % - ${sigla}`, 'percentual']];
  }
  function exibirCampo(ob, chave, tipo) {
    if (!chave) return '-';
    const valor = get(ob, chave);
    if (tipo === 'percentual') return percentualSemTop(valor);
    if (tipo === 'numero') return formatar(valor);
    if (tipo === 'inteiro') return formatar(valor, 0);
    return separar(valor);
  }
  function destacarPercentual(ob, chave) {
    if (!chave || chave.startsWith('ABCZ | ')) return false;
    const n = numero(get(ob, chave));
    return n !== null && n >= 0 && n <= 2;
  }
  function destacarDeca(ob, chave) {
    const valor = numero(get(ob, chave));
    return valor !== null && Number.isFinite(valor) && valor >= 1 && valor < 2;
  }
  function indicadoresPrincipais(ob) {
    const grade = el('div', 'touros-indicadores');
    const dados = [
      ['MGTe', 'ANCP | MGTe', [['ACC', 'ANCP | ACC_MGTe', 'inteiro'], ['TOP', 'ANCP | TOP_MGTe', 'percentual']]],
      ['IQG', 'GENEPLUS | IQGg', [['TOP', 'GENEPLUS | Pt IQGg Básico', 'percentual'], ['Classe', 'GENEPLUS | Classe IQGg', 'texto']]],
      ['iABCZ', 'ABCZ | iABCZg', [['DECA', 'ABCZ | DECA', 'texto'], ['P%', 'ABCZ | P %', 'percentual'], ['F%', 'ABCZ | F %', 'percentual']]]
    ];
    dados.forEach(([rotulo, chave, complementos]) => {
      const cartao = indicador(rotulo, get(ob, chave));
      complementos.forEach(([titulo, coluna, tipo]) => {
        const linha = el('small', 'touros-indicador-detalhe');
        linha.append(el('span', '', titulo + ': '));
        const valor = el('span', '', exibirCampo(ob, coluna, tipo));
        if ((tipo === 'percentual' && destacarPercentual(ob, coluna)) || (titulo === 'DECA' && destacarDeca(ob, coluna))) valor.classList.add('touros-percentual-destaque');
        linha.append(valor); cartao.append(linha);
      });
      grade.append(cartao);
    });
    return grade;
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
    const indicadores = indicadoresPrincipais(ob);
    indicadores.classList.add('touros-indicadores-card');
    corpo.append(logosAvaliacoes(), indicadores);
      if (categoria && programa !== 'nome' && FILTROS_TECNICOS[categoria]) {
        const siglas = FILTROS_TECNICOS[categoria].campos[programa] || [];
        if (siglas.length) {
          const tabela = el('div', 'touros-card-deps-tabela');
          tabela.style.gridTemplateColumns = `42px repeat(${siglas.length}, minmax(0,1fr))`;
            const rotulos = camposAvaliacao(programa, siglas[0]).map(c => c[0]);
            tabela.classList.add('touros-card-deps-linhas-' + rotulos.length);
          const legenda = el('div', 'touros-card-deps-coluna touros-card-deps-legenda');
            ['', ...rotulos].forEach(t => legenda.append(el('span', '', t)));
            tabela.append(legenda);
            siglas.forEach(sigla => {
              const coluna = el('div', 'touros-card-deps-coluna');
              if (sigla === caracteristica) coluna.classList.add('ativo');
              coluna.append(el('strong', '', sigla));
              camposAvaliacao(programa, sigla).forEach(([rotulo, chave, tipo]) => {
                const celula = el('span', '', exibirCampo(ob, chave, tipo));
                if ((tipo === 'percentual' && destacarPercentual(ob, chave)) || (rotulo === 'DECA' && destacarDeca(ob, chave))) celula.classList.add('touros-percentual-destaque');
                coluna.append(celula);
              });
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

    // Relatorios independentes do DOM da pagina. A4, 10 mm de margem.
    const htmlSeguro = v => String(v ?? '-').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    function valorRelatorio(ob, chave, tipo='texto') { return htmlSeguro(exibirCampo(ob,chave,tipo)); }
    function imgRelatorio(animal) {
      const id=encodeURIComponent(animal.id);
      const nomes=[`${id}.jpg`,`${id.toLowerCase()}.jpg`,`${id}.JPG`,`${id.toLowerCase()}.JPG`];
      return `<img class="foto" src="${PASTA_FOTOS}${nomes[0]}" data-alternativas="${nomes.map(n=>PASTA_FOTOS+n).join('|')}" alt="Foto do reprodutor">`;
    }
    function indicesRelatorio(ob) {
      const grupos=[
        ['MGTe','ANCP | MGTe',[['ACC','ANCP | ACC_MGTe','inteiro'],['TOP','ANCP | TOP_MGTe','percentual']]],
        ['IQG','GENEPLUS | IQGg',[['TOP','GENEPLUS | Pt IQGg Básico','percentual'],['Classe','GENEPLUS | Classe IQGg','texto']]],
        ['iABCZ','ABCZ | iABCZg',[['DECA','ABCZ | DECA','texto'],['P%','ABCZ | P %','percentual'],['F%','ABCZ | F %','percentual']]]
      ];
      return `<div class="indices">${grupos.map(([nome,chave,extras])=>`<div class="indice"><b>${nome}</b><strong>${valorRelatorio(ob,chave,'numero')}</strong>${extras.map(([t,k,ty])=>`<span>${t}: <em class="${t==='DECA'&&destacarDeca(ob,k)||ty==='percentual'&&destacarPercentual(ob,k)?'amarelo':''}">${valorRelatorio(ob,k,ty)}</em></span>`).join('')}</div>`).join('')}</div>`;
    }
    function cabecalhoRelatorio(titulo) { return `<header class="cab"><img src="imagens/logo_eao_azul.png" alt="EAO"><h1>${titulo}</h1></header>`; }
    function miniAnimal(animal) {
      const ob=animal.dados;
      return `<article class="mini"><div class="mini-foto">${imgRelatorio(animal)}</div><div class="mini-corpo"><small>${htmlSeguro(animal.id)}</small><h2>${htmlSeguro(get(ob,'ABCZ | NOME'))}</h2><p>Nascimento: ${htmlSeguro(get(ob,'ABCZ | NASC'))}</p><div class="parentes"><span><b>PAI</b>${htmlSeguro(get(ob,'ABCZ | PAI'))}</span><span><b>MÃE</b>${htmlSeguro(get(ob,'ABCZ | MÃE'))}</span><span class="avo"><b>AVÔ MATERNO</b>${htmlSeguro(get(ob,'ABCZ | AVÔ MATERNO'))}</span></div>${indicesRelatorio(ob)}</div></article>`;
    }
    function arvoreRelatorio(animal) {
      const ob=animal.dados;
      const col=(chave,titulo)=>`<div class="no"><b>${htmlSeguro(get(ob,chave))}</b>${titulo !== 'REPRODUTOR' && identificacaoAncestral(ob,titulo) ? `<span class="registro">${htmlSeguro(identificacaoAncestral(ob,titulo))}</span>` : ''}<small>${titulo}</small></div>`;
      return `<div class="arvore"><div class="geracao animal">${col('ABCZ | NOME','REPRODUTOR')}</div><div class="geracao pais">${col('ABCZ | PAI','PAI')}${col('ABCZ | MÃE','MÃE')}</div><div class="geracao avos">${col('ABCZ | AVÔ PATERNO','AVÔ PATERNO')}${col('ABCZ | AVÓ PATERNA','AVÓ PATERNA')}${col('ABCZ | AVÔ MATERNO','AVÔ MATERNO')}${col('ABCZ | AVÓ MATERNA','AVÓ MATERNA')}</div></div>`;
    }
    function tabelaRelatorio(titulo,codigo,config) {
      const linhas=[];
      for(let i=0;i<config.length;i+=10){
        const lote=config.slice(i,i+10).map(x=>x[0]);
        const rotulos=camposAvaliacao(codigo,lote[0]).map(x=>x[0]);
        linhas.push(`<table class="deps"><thead><tr><th></th>${lote.map(x=>`<th>${htmlSeguro(x)}</th>`).join('')}</tr></thead><tbody>${rotulos.map((r,j)=>`<tr><th>${r}</th>${lote.map(sigla=>{const [rot,chave,tipo]=camposAvaliacao(codigo,sigla)[j];const marca=(rot==='DECA'&&destacarDeca(window.__relatorioOb,chave))||(tipo==='percentual'&&destacarPercentual(window.__relatorioOb,chave));return `<td class="${marca?'amarelo':''}">${valorRelatorio(window.__relatorioOb,chave,tipo)}</td>`;}).join('')}</tr>`).join('')}</tbody></table>`);
      }
      const programa = codigo === 'mgte' ? 'ANCP' : codigo === 'iqg' ? 'Geneplus' : 'PMGZ';
      const data = rodapeAvaliacao(programa, window.__relatorioOb);
      return `<section class="avaliacao"><h3>${titulo}</h3>${linhas.join('')}${data ? `<p class="data-avaliacao-pdf">${htmlSeguro(data)}</p>` : ''}</section>`;
    }
    function fichaRelatorio(animal){
      const ob=animal.dados;
      window.__relatorioOb=ob;
      return `<section class="pagina ficha">${cabecalhoRelatorio('FICHA DE AVALIAÇÃO GENÉTICA INDIVIDUAL')}<div class="topo"><div class="topo-foto">${imgRelatorio(animal)}</div><div class="topo-dados"><small>${htmlSeguro(animal.id)}</small><h2>${htmlSeguro(get(ob,'ABCZ | NOME'))}</h2><div class="dados"><span><b>Registro</b>${htmlSeguro(animal.id)}</span><span><b>Nascimento</b>${htmlSeguro(get(ob,'ABCZ | NASC'))}</span><span><b>Raça</b>${htmlSeguro(get(ob,'ANCP | Raça'))}</span><span><b>Central</b>${htmlSeguro(get(ob,'CENTRAL'))}</span></div>${indicesRelatorio(ob)}</div></div><h3 class="titulo-secao">Genealogia</h3>${arvoreRelatorio(animal)}${tabelaRelatorio('Avaliações ANCP','mgte',configuracoesANCP())}${tabelaRelatorio('Avaliações Geneplus','iqg',configuracoesGeneplus())}${tabelaRelatorio('Avaliações PMGZ','iabcz',configuracoesABCZ())}</section>`;
    }
    function abrirImpressao(tipo, animais) {
      if(!animais.length){alert('Nenhum animal para imprimir.');return;}
      const janela=window.open('','_blank');
      if(!janela){alert('Permita janelas pop-up para gerar o PDF.');return;}
      const paginas=tipo==='ficha'?fichaRelatorio(animais[0]):Array.from({length:Math.ceil(animais.length/4)},(_,i)=>`<section class="pagina catalogo">${cabecalhoRelatorio('TOUROS DE CENTRAL')}<div class="quadros">${animais.slice(i*4,i*4+4).map(miniAnimal).join('')}</div></section>`).join('');
      const css=`@page{size:A4 portrait;margin:10mm}*{box-sizing:border-box}html,body{margin:0;padding:0;color:#0b294c;font-family:Arial,sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact}.pagina{width:190mm;height:277mm;overflow:hidden;break-after:page;page-break-after:always}.pagina:last-child{break-after:auto;page-break-after:auto}.cab{height:16mm;display:flex;align-items:center;gap:8mm;border-bottom:1px solid #a9bed3;margin-bottom:3mm}.cab img{width:27mm;max-height:14mm;object-fit:contain}.cab h1{font-size:13pt;margin:0}.foto{width:100%;height:100%;object-fit:cover}.quadros{height:256mm;display:grid;grid-template-columns:repeat(2,minmax(0,1fr));grid-template-rows:repeat(2,minmax(0,1fr));gap:3mm}.mini{border:1px solid #cbd9e8;border-radius:2mm;overflow:hidden;min-width:0}.mini-foto{height:43mm}.mini-corpo{padding:2mm}.mini small,.topo-dados>small{color:#1766b5;font-weight:bold;font-size:7pt}.mini h2{font-size:11pt;margin:1mm 0}.mini p{font-size:7pt;margin:1mm 0}.parentes{display:grid;grid-template-columns:1fr 1fr;gap:1mm;margin:2mm 0}.parentes span{background:#f0f5fb;text-align:center;padding:1mm;font-size:6.5pt;min-height:10mm}.parentes b{display:block;font-size:6pt;color:#56708b}.parentes .avo{grid-column:1/-1;min-height:8mm}.indices{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:1mm}.indice{background:#eef4fb;padding:1.5mm 1mm;text-align:center;display:flex;flex-direction:column;align-items:center;gap:.4mm;min-width:0}.indice b{font-size:7pt;color:#42698e}.indice strong{font-size:10pt}.indice span{font-size:6.4pt;white-space:nowrap}.indice em{font-style:normal}.amarelo{background:#fff1ac!important;border-radius:1mm}.topo{display:grid;grid-template-columns:35% 1fr;gap:3mm;height:48mm}.topo-foto{height:46mm;overflow:hidden;border-radius:2mm}.topo-dados h2{font-size:15pt;margin:1mm 0 2mm}.dados{display:grid;grid-template-columns:1fr 1fr;gap:1mm;margin-bottom:2mm}.dados span{font-size:8pt;border-bottom:1px solid #dce5ee;padding-bottom:1mm}.dados b{display:block;color:#55718b;font-size:6.5pt}.ficha .indice{padding:1mm}.ficha .indice strong{font-size:9pt}.ficha .indice span{font-size:6pt}.titulo-secao,.avaliacao h3{font-size:9pt;margin:1.5mm 0 1mm}.arvore{height:35mm;display:grid;grid-template-columns:1.05fr 1fr 1fr;gap:4mm;align-items:center}.geracao{display:grid;gap:1mm}.animal{grid-template-rows:14mm}.pais{grid-template-rows:14mm 14mm;gap:5mm}.avos{grid-template-rows:repeat(4,8mm);gap:.6mm}.no{border:1px solid #cbd9e8;background:#f4f8fc;text-align:center;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:.5mm;min-width:0}.no b{font-size:6.5pt;line-height:1.05;overflow-wrap:anywhere}.no small{font-size:5.3pt;color:#597b99;margin-top:.5mm}.no .registro{font-size:5.3pt;color:#1766b5;line-height:1.1}.avaliacao{margin:1mm 0 2mm}.avaliacao h3{margin:1mm 0}.deps{border-collapse:separate;border-spacing:.5mm;width:100%;table-layout:fixed;margin-bottom:1mm}.deps th,.deps td{background:#f4f8fc;border:1px solid #d2dfec;text-align:center;padding:.6mm .3mm;font-size:6.3pt;line-height:1.05;overflow-wrap:anywhere;font-weight:400}.deps thead th,.deps tbody th{font-weight:700}.deps th:first-child{width:11mm}.deps tbody td.amarelo{background:#fff1ac}.ficha{font-size:8pt}.data-avaliacao-pdf{font-size:6.4pt;font-weight:700;color:#0b2545;margin:.4mm 0 1mm}`;
      const origem=new URL('.',location.href).href;
      janela.document.open();
      janela.document.write(`<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><base href="${origem}"><title>${tipo==='ficha'?'Ficha individual':'Touros de Central'}</title><style>${css}</style></head><body>${paginas}<script>document.querySelectorAll('img[data-alternativas]').forEach(img=>{const urls=img.dataset.alternativas.split('|');let i=0;img.onerror=()=>{i++;if(i<urls.length)img.src=urls[i];else img.style.visibility='hidden'}});window.addEventListener('load',()=>{Promise.all([...document.images].map(i=>i.complete?Promise.resolve():new Promise(r=>{i.onload=r;i.onerror=r}))).then(()=>setTimeout(()=>window.print(),350))});<\/script></body></html>`);
      janela.document.close();
      delete window.__relatorioOb;
    }
  function botaoImprimir(rotulo, acao) {
    const b=el('button','touros-imprimir',rotulo);b.type='button';b.addEventListener('click',acao);return b;
  }
  function inserirBotaoCatalogo(grade) {
    const titulo=document.querySelector('.touros-intro h2');
    if (!titulo || document.querySelector('#touros-imprimir-catalogo')) return;
    const intro=titulo.closest('.touros-intro'); const faixa=el('div','touros-cabecalho-acoes touros-cabecalho-catalogo');intro.parentNode.insertBefore(faixa,intro);faixa.append(intro);
    const b=botaoImprimir('IMPRIMIR CATÁLOGO',()=>abrirImpressao('catalogo',listaImpressao));
    b.id='touros-imprimir-catalogo';faixa.append(b);
  }

  function montarCatalogo(animais) {
    const grade=document.querySelector('#touros-grade');
    const busca=document.querySelector('#touros-busca');
    const seletor=document.querySelector('#touros-ordenacao');
    const contagem=document.querySelector('#touros-contagem');
    if (!grade || !busca || !seletor) return;
    inserirBotaoCatalogo(grade);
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
      listaImpressao = lista;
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

  const AJUDA_ANCP = [["MGTe", "Mérito Genético Total Econômico", "Índice econômico que resume o mérito genético do animal considerando diversas características importantes para produção de carne.", "Índice que combina várias DEPs ponderadas economicamente para estimar o retorno financeiro esperado da progênie.", "Índice econômico", "R$ (valor econômico estimado)", "Quanto maior o valor, maior o potencial econômico da progênie do animal."], ["D3P", "Probabilidade de Parto Precoce", "Avalia a capacidade genética do animal de produzir filhas que apresentem maior probabilidade de parir precocemente.", "Diferença esperada na probabilidade de parto precoce das filhas.", "Reprodução", "Percentual (%)", "Valores maiores indicam maior probabilidade de filhas iniciarem reprodução mais cedo."], ["DIPP", "Idade ao Primeiro Parto", "Relacionada à precocidade reprodutiva das filhas.", "Diferença esperada na idade ao primeiro parto da progênie.", "Reprodução", "Dias", "Valores menores indicam maior precocidade reprodutiva."], ["DPE365", "Perímetro Escrotal aos 365 dias", "Avalia a capacidade genética de transmitir maior perímetro escrotal aos filhos machos aos 365 dias.", "Diferença esperada no perímetro escrotal da progênie aos 365 dias.", "Reprodução masculina", "cm", "Valores maiores indicam maior fertilidade e precocidade sexual."], ["DPE450", "Perímetro Escrotal aos 450 dias", "Relacionada ao desenvolvimento testicular da progênie aos 450 dias.", "Diferença esperada no perímetro escrotal da progênie aos 450 dias.", "Reprodução masculina", "cm", "Valores maiores indicam maior potencial reprodutivo."], ["DIPM", "Idade ao Primeiro Parto da Mãe", "Avalia a precocidade reprodutiva das fêmeas da linhagem materna.", "Diferença esperada na idade ao primeiro parto das filhas.", "Reprodução", "Dias", "Valores menores indicam maior precocidade reprodutiva."], ["DPG", "Peso ao Ganho Pós-Desmama", "Relacionada ao ganho de peso após a desmama.", "Diferença esperada no ganho de peso da progênie após a desmama.", "Crescimento", "kg", "Valores maiores indicam maior crescimento após a desmama."], ["DPN", "Peso ao Nascer", "Relacionada ao peso ao nascimento da progênie.", "Diferença esperada no peso ao nascer da progênie.", "Crescimento", "kg", "Valores maiores indicam tendência de bezerros mais pesados ao nascer."], ["MFPP", "Mérito Fenotípico para Produção de Leite", "Relacionada à capacidade materna das filhas.", "Diferença esperada na habilidade materna da progênie.", "Habilidade materna", "Escala genética", "Valores maiores indicam maior produção de leite nas filhas."], ["DFPP", "Diferença Fenotípica para Produção de Leite", "Relacionada à capacidade materna transmitida à progênie.", "Diferença esperada na produção de leite das filhas.", "Habilidade materna", "Escala genética", "Valores maiores indicam maior habilidade materna."], ["DSTAY", "Probabilidade de Permanência no Rebanho", "Avalia a longevidade produtiva das filhas.", "Diferença esperada na probabilidade de permanência produtiva das filhas.", "Reprodução / longevidade", "%", "Valores maiores indicam maior chance de filhas permanecerem produtivas no rebanho."], ["DSTAY54", "Permanência no Rebanho até 54 meses", "Avalia a probabilidade de as fêmeas permanecerem produtivas até essa idade.", "Diferença esperada na permanência produtiva até 54 meses.", "Reprodução / longevidade", "%", "Valores maiores indicam maior longevidade produtiva."], ["MP120", "Habilidade Materna aos 120 dias", "Avalia o efeito materno no crescimento inicial do bezerro.", "Diferença esperada no peso da progênie devido à habilidade materna.", "Habilidade materna", "kg", "Valores maiores indicam maior produção de leite e cuidado materno."], ["MP210", "Habilidade Materna aos 210 dias", "Relacionada ao desempenho da progênie até a desmama.", "Diferença esperada no peso da progênie devido ao efeito materno.", "Habilidade materna", "kg", "Valores maiores indicam maior habilidade materna."], ["MTP210", "Mérito Total Materno", "Combina crescimento direto e habilidade materna até a desmama.", "Diferença esperada no desempenho total da progênie até a desmama.", "Índice materno", "kg", "Valores maiores indicam melhor desempenho geral até a desmama."], ["DP120", "Peso aos 120 dias", "Relacionada ao crescimento inicial da progênie.", "Diferença esperada no peso da progênie aos 120 dias.", "Crescimento", "kg", "Valores maiores indicam maior crescimento inicial."], ["DP210", "Peso aos 210 dias", "Relacionada ao peso à desmama.", "Diferença esperada no peso da progênie aos 210 dias.", "Crescimento", "kg", "Valores maiores indicam maior peso à desmama."], ["DP365", "Peso aos 365 dias", "Relacionada ao crescimento ao redor de um ano de idade.", "Diferença esperada no peso da progênie aos 365 dias.", "Crescimento", "kg", "Valores maiores indicam maior potencial de crescimento."], ["DP450", "Peso aos 450 dias", "Relacionada ao crescimento ao sobreano.", "Diferença esperada no peso da progênie aos 450 dias.", "Crescimento", "kg", "Valores maiores indicam maior ganho de peso."], ["DAOL", "Área de Olho de Lombo", "Característica associada ao rendimento de carne.", "Diferença esperada na área do músculo Longissimus da progênie.", "Carcaça", "cm²", "Valores maiores indicam maior rendimento de carne."], ["DACAB", "Acabamento de Carcaça", "Relacionada à cobertura de gordura da carcaça.", "Diferença esperada na espessura de gordura da progênie.", "Carcaça", "mm", "Valores maiores indicam maior cobertura de gordura."], ["DMAR", "Marmoreio", "Relacionada à gordura intramuscular da carne.", "Diferença esperada no marmoreio da carne da progênie.", "Qualidade de carne", "Escala genética", "Valores maiores indicam maior marmoreio."], ["DMAC", "Maciez da Carne", "Relacionada à qualidade sensorial da carne.", "Diferença esperada na maciez da carne da progênie.", "Qualidade de carne", "Escala genética", "Valores maiores indicam carne mais macia."], ["DPS", "Perímetro Escrotal ao Sobreano", "Relacionada ao desenvolvimento testicular da progênie.", "Diferença esperada no perímetro escrotal da progênie.", "Reprodução masculina", "cm", "Valores maiores indicam maior fertilidade."], ["DMS", "Musculosidade", "Avalia o desenvolvimento muscular da progênie.", "Diferença esperada na musculosidade da progênie.", "Carcaça", "Escala genética", "Valores maiores indicam maior musculatura."], ["DFRAME", "Estrutura Corporal", "Relacionada ao tamanho corporal da progênie.", "Diferença esperada no tamanho corporal da progênie.", "Morfologia", "Escala genética", "Valores maiores indicam maior estrutura corporal."], ["DMOCHO", "Presença de Mocho", "Relacionada à genética de animais sem chifres.", "Diferença esperada na probabilidade de animais mochos na progênie.", "Característica genética", "Probabilidade genética", "Valores maiores indicam maior chance de filhos mochos."], ["MGTe_CR", "Mérito Econômico para Cria", "Índice econômico voltado para sistemas de cria.", "Retorno econômico esperado da progênie em sistemas de cria.", "Índice econômico", "R$", "Valores maiores indicam maior retorno econômico na fase de cria."], ["MGTe_RE", "Mérito Econômico para Recria", "Índice econômico para sistemas de recria.", "Retorno econômico esperado da progênie na recria.", "Índice econômico", "R$", "Valores maiores indicam maior retorno econômico nessa fase."], ["MGTe_CO", "Mérito Econômico para Confinamento", "Índice econômico voltado à fase de terminação.", "Retorno econômico esperado da progênie em sistemas de confinamento.", "Índice econômico", "R$", "Valores maiores indicam maior eficiência econômica na terminação."], ["MGTe_F1", "Mérito Econômico para Produção de F1", "Índice econômico voltado à produção de animais cruzados.", "Retorno econômico esperado da progênie em cruzamentos industriais.", "Índice econômico", "R$", "Valores maiores indicam maior potencial econômico em cruzamentos."]];
  const AJUDA_GENEPLUS = [["IQG", "Índice de Qualificação Genética", "O IQG é o índice principal do Geneplus e resume, em um único valor, o mérito genético do animal para várias características economicamente importantes. Ele representa o potencial do animal para transmitir à sua progênie um conjunto favorável de genes ligados à produtividade, reprodução, carcaça e eficiência.", "Índice que combina várias DEPs em uma única medida de mérito genético global.", "Índice bioeconômico.", "Índice próprio do programa.", "Quanto maior, melhor. Em geral, animais com IQG mais alto tendem a produzir progênies geneticamente mais equilibradas e economicamente mais interessantes."], ["PN", "Peso ao Nascer", "A DEP PN expressa a diferença esperada na progênie para peso ao nascer. Ela indica a capacidade do animal de transmitir genes para filhos mais leves ou mais pesados ao nascimento.", "Diferença esperada no peso ao nascer da progênie.", "Crescimento.", "Quilogramas (kg).", "Deve ser analisada com equilíbrio. Valores muito altos podem aumentar o risco de dificuldade de parto, principalmente em novilhas."], ["P120-EM", "Peso Materno aos 120 dias", "A DEP P120-EM, que em alguns materiais do Geneplus também aparece resumida como PM, expressa a diferença esperada na progênie devido ao efeito materno das filhas do animal avaliado. Ela está ligada principalmente à produção de leite e à habilidade materna até os 120 dias.", "Diferença esperada no peso da progênie aos 120 dias devido ao efeito materno.", "Habilidade materna.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas com melhor habilidade materna nessa fase inicial."], ["TM120", "Total Materno aos 120 dias", "A DEP TM120 expressa a diferença esperada na progênie considerando o efeito total materno aos 120 dias. Ela combina a influência de crescimento e o efeito materno, refletindo o potencial total para desempenho da progênie nessa idade.", "Diferença esperada no desempenho da progênie aos 120 dias considerando efeito direto e materno.", "Índice materno.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior potencial total para desempenho inicial da progênie."], ["PD", "Peso à Desmama", "A DEP PD expressa a diferença esperada na progênie para peso à desmama. Ela mostra a capacidade do animal de transmitir genes para maior crescimento até essa fase.", "Diferença esperada no peso da progênie à desmama.", "Crescimento.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir bezerros mais pesados à desmama."], ["TMD", "Total Materno à Desmama", "A DEP TMD expressa a diferença esperada na progênie considerando o efeito total materno até a desmama. Ela reúne crescimento e habilidade materna, sendo uma medida importante da capacidade de produzir filhas que desmamem bezerros mais pesados.", "Diferença esperada no desempenho da progênie à desmama considerando efeito direto e materno.", "Índice materno.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas com melhor capacidade de desmamar bezerros pesados."], ["PS", "Peso ao Sobreano", "A DEP PS expressa a diferença esperada na progênie para peso ao sobreano. Ela indica a capacidade do animal de transmitir genes para maior crescimento nessa fase mais avançada da recria.", "Diferença esperada no peso da progênie ao sobreano.", "Crescimento.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior potencial de crescimento da progênie até o sobreano."], ["GPD", "Ganho Pós-Desmama", "A DEP GPD expressa a diferença esperada na progênie para ganho de peso após a desmama. Ela mostra o potencial genético do animal para produzir filhos com melhor desempenho nessa fase.", "Diferença esperada no ganho de peso da progênie após a desmama.", "Crescimento.", "Quilogramas (kg) ou ganho médio no período, conforme o relatório do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com melhor desempenho pós-desmama."], ["CFD", "Conformação Frigorífica à Desmama", "A DEP CFD expressa a diferença esperada na progênie para conformação frigorífica na fase da desmama. Ela reflete o tipo corporal e a aptidão para produção de carne nessa idade.", "Diferença esperada na conformação frigorífica da progênie à desmama.", "Morfológica / frigorífica.", "Escala de avaliação do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com melhor tipo frigorífico já na desmama."], ["CFS", "Conformação Frigorífica ao Sobreano", "A DEP CFS expressa a diferença esperada na progênie para conformação frigorífica ao sobreano. Ela avalia o tipo corporal voltado à produção de carne nessa fase.", "Diferença esperada na conformação frigorífica da progênie ao sobreano.", "Morfológica / frigorífica.", "Escala de avaliação do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com melhor conformação frigorífica ao sobreano."], ["HP/STAY", "Habilidade de Permanência", "A DEP HP/STAY expressa a diferença esperada na progênie para a probabilidade de produzir filhas que permaneçam produtivas no rebanho por mais tempo. É uma característica importante de longevidade e eficiência reprodutiva das matrizes.", "Diferença esperada na probabilidade de permanência produtiva das filhas.", "Reprodução / longevidade.", "Percentual (%).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas mais longevas e reprodutivamente eficientes."], ["PES", "Perímetro Escrotal ao Sobreano", "A DEP PES expressa a diferença esperada na progênie para perímetro escrotal ao sobreano. Ela indica a capacidade do animal de transmitir genes para maior desenvolvimento testicular nessa fase.", "Diferença esperada no perímetro escrotal da progênie ao sobreano.", "Reprodução masculina.", "Centímetros (cm).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhos com melhor desenvolvimento reprodutivo."], ["IPP", "Idade ao Primeiro Parto", "A DEP IPP expressa a diferença esperada na progênie para a idade ao primeiro parto das filhas do animal avaliado. É uma medida importante de precocidade reprodutiva.", "Diferença esperada na idade ao primeiro parto da progênie.", "Reprodução.", "Dias.", "Quanto menor, melhor. Valores menores indicam maior tendência de produzir filhas mais precoces reprodutivamente."], ["PP30", "Probabilidade de Parto até 30 meses", "A DEP PP30 expressa a diferença esperada na progênie para a probabilidade de produzir filhas que consigam parir até os 30 meses de idade. Ela reforça a avaliação de precocidade reprodutiva.", "Diferença esperada na probabilidade de parto das filhas até 30 meses.", "Reprodução.", "Percentual (%).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas mais precoces sexual e reprodutivamente."], ["RD", "Relação de Desmama", "A DEP RD expressa a diferença esperada na progênie para relação de desmama, comparando o desempenho do bezerro em relação aos contemporâneos nessa fase. Ela ajuda a identificar animais cuja progênie se destaca no ambiente em que foi avaliada.", "Diferença esperada na relação de desmama da progênie.", "Eficiência produtiva.", "Percentual (%) ou índice relativo do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com melhor destaque relativo à desmama."], ["AOL", "Área de Olho de Lombo", "A DEP AOL expressa a diferença esperada na progênie para área de olho de lombo. Ela está relacionada à musculosidade e ao rendimento de carcaça.", "Diferença esperada na área de olho de lombo da progênie.", "Carcaça.", "Centímetros quadrados (cm²).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com melhor rendimento de carne e musculosidade."], ["EGS", "Espessura de Gordura Subcutânea", "A DEP EGS expressa a diferença esperada na progênie para espessura de gordura subcutânea. Ela está relacionada à cobertura e ao acabamento da carcaça.", "Diferença esperada na espessura de gordura subcutânea da progênie.", "Carcaça.", "Medida de espessura, usualmente em mm ou décimos de mm, conforme o relatório do programa.", "Quanto maior, melhor, dentro de equilíbrio. Valores maiores indicam maior tendência de produzir progênie com melhor acabamento de carcaça."], ["MAR", "Marmoreio", "A DEP MAR expressa a diferença esperada na progênie para marmoreio. Ela está relacionada à gordura intramuscular da carne, importante para qualidade sensorial.", "Diferença esperada no marmoreio da carne da progênie.", "Qualidade de carne.", "Escala de avaliação do programa ou percentual, conforme o relatório.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com carne mais marmorizada."], ["CAR", "Consumo Alimentar Residual", "A DEP CAR expressa a diferença esperada na progênie para eficiência alimentar, considerando o quanto os filhos tendem a consumir a menos ou a mais do que o esperado para seu nível de produção.", "Diferença esperada no consumo alimentar residual da progênie.", "Eficiência alimentar.", "Quilogramas por dia (kg/dia) ou equivalente do programa.", "Quanto menor, melhor. Valores menores indicam maior tendência de produzir progênie mais eficiente, que consome menos para manter desempenho."]];
  const AJUDA_PMGZ = [["iABCZ", "Índice ABCZ", "O iABCZ é o índice econômico do PMGZ que resume, em um único valor, a capacidade genética esperada do animal para transmitir à sua progênie um conjunto de características importantes de crescimento, maternal, reprodução e carcaça.", "Índice que combina várias DEPs em uma única medida de mérito genético global.", "Índice bioeconômico.", "Índice próprio do programa.", "Quanto maior, melhor. Em geral, animais com iABCZ mais alto tendem a produzir progênies geneticamente mais equilibradas e economicamente mais interessantes."], ["PD-ED", "Peso à Desmama / Efeito Direto", "A DEP PD-ED expressa a diferença esperada na progênie para peso à desmama, mostrando a capacidade do animal de transmitir genes para maior crescimento até essa fase.", "Diferença esperada no peso da progênie à desmama, considerando o efeito direto do próprio animal.", "Crescimento.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir bezerros mais pesados à desmama."], ["PA-ED", "Peso ao Ano / Efeito Direto", "A DEP PA-ED expressa a diferença esperada na progênie para peso ao ano, refletindo a capacidade do animal de transmitir genes para maior crescimento nessa idade.", "Diferença esperada no peso da progênie ao ano, considerando o efeito direto do próprio animal.", "Crescimento.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior potencial de crescimento da progênie até essa fase."], ["PS-ED", "Peso ao Sobreano / Efeito Direto", "A DEP PS-ED expressa a diferença esperada na progênie para peso ao sobreano, indicando a capacidade do animal de transmitir genes para maior crescimento em fase mais avançada da recria.", "Diferença esperada no peso da progênie ao sobreano, considerando o efeito direto do próprio animal.", "Crescimento.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie mais pesada ao sobreano."], ["PM-EM", "Peso Materno / Efeito Materno", "A DEP PM-EM expressa a diferença esperada na progênie devido ao efeito materno das filhas do animal avaliado, especialmente pela produção de leite e capacidade de criação nessa fase.", "Diferença esperada no desempenho da progênie atribuída ao efeito materno das filhas.", "Característica materna.", "Quilogramas (kg).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas com melhor habilidade materna."], ["IPP", "Idade ao Primeiro Parto", "A DEP IPP expressa a diferença esperada na progênie para a idade ao primeiro parto das filhas do animal avaliado. É uma medida importante de precocidade reprodutiva.", "Diferença esperada na idade ao primeiro parto da progênie.", "Reprodução.", "Dias.", "Quanto menor, melhor. Valores menores indicam maior tendência de produzir filhas mais precoces reprodutivamente."], ["STAY", "Stayability", "A DEP STAY expressa a diferença esperada na progênie para a probabilidade de produzir filhas que permaneçam produtivas no rebanho por mais tempo. É uma característica importante de longevidade reprodutiva.", "Diferença esperada na capacidade de permanência produtiva das filhas no rebanho.", "Reprodução / longevidade.", "Percentual (%).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas mais longevas e produtivas."], ["PE-365", "Perímetro Escrotal aos 365 dias", "A DEP PE-365 expressa a diferença esperada na progênie para perímetro escrotal aos 365 dias, refletindo a capacidade do animal de transmitir genes para maior desenvolvimento testicular nessa idade.", "Diferença esperada no perímetro escrotal da progênie aos 365 dias.", "Reprodução masculina.", "Centímetros (cm).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhos com melhor desenvolvimento reprodutivo."], ["AOL", "Área de Olho de Lombo", "A DEP AOL expressa a diferença esperada na progênie para área de olho de lombo. Ela está relacionada à musculosidade e ao rendimento de carcaça.", "Diferença esperada na área de olho de lombo da progênie.", "Carcaça.", "Centímetros quadrados (cm²).", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com melhor rendimento de carne e musculosidade."], ["ACAB", "Acabamento de Carcaça", "A DEP ACAB expressa a diferença esperada na progênie para acabamento de carcaça, relacionada à cobertura de gordura e à proteção da carcaça.", "Diferença esperada no acabamento da carcaça da progênie.", "Carcaça.", "Medida de espessura de gordura, geralmente expressa em mm ou décimos de mm conforme o relatório.", "Quanto maior, melhor, dentro de equilíbrio. Valores maiores indicam maior tendência de produzir progênie com melhor acabamento."], ["PN-ED", "Peso ao Nascimento / Efeito Direto", "A DEP PN-ED expressa a diferença esperada na progênie para peso ao nascer, indicando a capacidade do animal de transmitir genes para filhos mais leves ou mais pesados ao nascimento.", "Diferença esperada no peso ao nascer da progênie, considerando o efeito direto do próprio animal.", "Crescimento.", "Quilogramas (kg).", "Deve ser analisada com equilíbrio. Valores muito altos podem aumentar o risco de dificuldade de parto, principalmente em novilhas."], ["PSN", "Precocidade Sexual Natural", "A DEP PSN mede a probabilidade de um reprodutor ou matriz gerar filhas capazes de produzir um bezerro até os 30 meses de idade. É uma característica recente do PMGZ voltada à seleção de fêmeas mais precoces.", "Diferença esperada na probabilidade de produzir filhas com maior precocidade sexual natural.", "Reprodução.", "Percentual (%) ou probabilidade, conforme o relatório do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir filhas sexualmente mais precoces."], ["MAR", "Marmoreio", "A DEP MAR expressa a diferença esperada na progênie para marmoreio. Ela está relacionada à gordura intramuscular da carne, importante para qualidade sensorial.", "Diferença esperada no marmoreio da carne da progênie.", "Qualidade de carne.", "Escala de avaliação do programa ou percentual, conforme o relatório.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie com carne mais marmorizada."], ["E", "Estrutura Corporal", "A DEP E expressa a diferença esperada na progênie para estrutura corporal, indicando tendência genética para maior ou menor porte corporal.", "Diferença esperada na estrutura corporal da progênie.", "Morfológica.", "Escala de avaliação do programa.", "Valores maiores indicam maior tendência de produzir progênie com maior estrutura corporal. O ideal depende do sistema de produção adotado."], ["P", "Precocidade", "A DEP P expressa a diferença esperada na progênie para precocidade, relacionada ao biotipo mais precoce e à facilidade de terminação.", "Diferença esperada na precocidade da progênie.", "Morfológica.", "Escala de avaliação do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie mais precoce."], ["M", "Musculosidade", "A DEP M expressa a diferença esperada na progênie para musculosidade, indicando a capacidade do animal de transmitir genes para maior expressão muscular nos filhos.", "Diferença esperada na musculosidade da progênie.", "Morfológica.", "Escala de avaliação do programa.", "Quanto maior, melhor. Valores maiores indicam maior tendência de produzir progênie mais musculosa."]];
  function abrirAjudaANCP(programa = 'ANCP') {
    const dadosAjuda = programa === 'Geneplus' ? AJUDA_GENEPLUS : programa === 'PMGZ' ? AJUDA_PMGZ : AJUDA_ANCP;
    const tituloPrograma = programa === 'Geneplus' ? 'GENEPLUS' : programa;
    if(document.querySelector('.touros-ajuda-overlay')) return;
    const overlay=el('div','touros-ajuda-overlay');
    const dialogo=el('section','touros-ajuda-dialogo');
    dialogo.setAttribute('role','dialog');dialogo.setAttribute('aria-modal','true');dialogo.setAttribute('aria-labelledby','titulo-ajuda-ancp');
    const cab=el('header','touros-ajuda-cabecalho');
    const titulo=el('h2','', tituloPrograma+': Significado das DEPs');titulo.id='titulo-ajuda-ancp';
    const fechar=el('button','touros-ajuda-fechar','×');fechar.type='button';fechar.setAttribute('aria-label','Fechar ajuda');
    cab.append(titulo,fechar);
    const conteudo=el('div','touros-ajuda-conteudo');
    const logo=el('img','touros-ajuda-logo');logo.src=programa === 'Geneplus' ? 'imagens/logo_geneplus.png' : programa === 'PMGZ' ? 'imagens/logo_pmgz.png' : 'imagens/logo_ancp.png';logo.alt=tituloPrograma;conteudo.append(logo);
    dadosAjuda.forEach(([sigla,nome,resumo,significado,grupo,unidade,interpretacao])=>{
      const artigo=el('article','touros-ajuda-item');
      artigo.append(el('h3','',sigla+' – '+nome),el('p','',resumo));
      [['Significado',significado],['Grupo de característica',grupo],['Unidade de medida',unidade],['Como interpretar',interpretacao]].forEach(([rotulo,valor])=>{
        const linha=el('p','');linha.append(el('strong','',rotulo+': '),document.createTextNode(valor));artigo.append(linha);
      });conteudo.append(artigo);
    });
    dialogo.append(cab,conteudo);overlay.append(dialogo);document.body.append(overlay);
    const anterior=document.activeElement;const rolagem=document.body.style.overflow;document.body.style.overflow='hidden';
    function encerrar(){overlay.remove();document.body.style.overflow=rolagem;document.removeEventListener('keydown',teclado);if(anterior?.focus)anterior.focus();}
    function teclado(e){if(e.key==='Escape')encerrar();if(e.key==='Tab'){const foco=[fechar];if(!foco.includes(document.activeElement)){e.preventDefault();fechar.focus();}}}
    fechar.addEventListener('click',encerrar);overlay.addEventListener('click',e=>{if(e.target===overlay)encerrar();});document.addEventListener('keydown',teclado);fechar.focus();
  }
  const COLUNAS_DATA_AVALIACAO = {
    ANCP: 'ANCP | DATA AVALIAÇÃO',
    Geneplus: 'GENEPLUS | DATA AVALIAÇÃO',
    PMGZ: 'ABCZ | DATA AVALIAÇÃO'
  };
  function rodapeAvaliacao(programa, ob) {
    const valor = limpo(get(ob, COLUNAS_DATA_AVALIACAO[programa]));
    return valor ? '* ' + valor : '';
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
    if(cabecalho && ['ANCP','Geneplus','PMGZ'].includes(programa)) {
      const faixa=el('div','touros-ajuda-titulo-faixa');
      cabecalho.parentNode.insertBefore(faixa,cabecalho);faixa.append(cabecalho);
      const ajuda=el('button','touros-ajuda-botao',(programa === 'Geneplus' ? 'GENEPLUS' : programa)+': Ajuda com o significado das DEPs');
      ajuda.type='button';ajuda.addEventListener('click',()=>abrirAjudaANCP(programa));faixa.append(ajuda);
    }
    const lista = configuracoes;
    const codigo = programa === 'ANCP' ? 'mgte' : programa === 'Geneplus' ? 'iqg' : 'iabcz';
    const rotulos = camposAvaliacao(codigo, lista[0][0]).map(c => c[0]);
    const painel = el('div', 'touros-deps-painel');
    const quantidade = 10;
    for (let inicio = 0; inicio < lista.length; inicio += quantidade) {
      const grupo = el('div', 'touros-deps-linha-grupo');
      const grade = el('div', 'touros-deps-grade touros-deps-q10');
      const legenda = el('div', 'touros-dep-card touros-dep-legenda');
      legenda.append(el('span', 'touros-dep-nome', ' '));
      rotulos.forEach(rotulo => legenda.append(el('span', 'touros-dep-valor', rotulo)));
      grade.append(legenda);
      for (const [sigla] of lista.slice(inicio, inicio + quantidade)) {
        const cartao = el('article', 'touros-dep-card touros-dep-coluna');
        cartao.append(el('h3', 'touros-dep-nome', sigla));
        camposAvaliacao(codigo, sigla).forEach(([rotulo, chave, tipo]) => {
          const celula = el('span', 'touros-dep-valor', exibirCampo(ob, chave, tipo));
          if ((tipo === 'percentual' && destacarPercentual(ob, chave)) || (rotulo === 'DECA' && destacarDeca(ob, chave))) celula.classList.add('touros-dep-top-destaque');
          cartao.append(celula);
        });
        grade.append(cartao);
      }
      grupo.append(grade); painel.append(grupo);
    }
    secao.append(painel);
    const data = rodapeAvaliacao(programa, ob);
    if (data) secao.append(el('p', 'touros-data-avaliacao', data));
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
    const acoes = el('div','touros-cabecalho-acoes');
    const imprimir = botaoImprimir('IMPRIMIR FICHA',()=>abrirImpressao('ficha',[animal]));
    acoes.append(voltar,imprimir); destino.append(acoes);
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
      const ind = indicadoresPrincipais(ob);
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
