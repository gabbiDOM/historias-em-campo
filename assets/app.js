/* Histórias em Campo — lê dados/dados.xlsx e monta o portal no navegador. */
(() => {
  'use strict';

  // Cada série (um save: jogo + nome + clube) tem a sua pasta em dados/series/<id>/ com
  // dados.xlsx (planilha do Drive), videos.json (feed do canal) e treinador.json.
  const SERIES_URL = 'dados/series.json';
  const serieUrl = (id, arquivo) => `dados/series/${id}/${arquivo}`;
  // Compartilhados entre as séries:
  const FOTOS_URL = 'dados/fotos.json'; // miniaturas da EA por nome; a coluna Foto da planilha tem prioridade
  const CLUBES_URL = 'dados/clubes.json'; // escudos, estádios e logos de campeonatos (Wikidata); a aba Clubes tem prioridade
  const FOTOS_CORPO_URL = 'dados/fotos-corpo.json'; // foto de corpo inteiro, usada no card do artilheiro
  const $app = document.getElementById('app');
  const $avisos = document.getElementById('avisos');

  // ---------- utilidades ----------
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
  const num = v => {
    if (v === '' || v == null) return null;
    const n = typeof v === 'number' ? v : Number(String(v).replace(',', '.'));
    return Number.isFinite(n) ? n : null;
  };
  const isOwnGoal = name => norm(name) === 'golcontra';
  const sim = v => ['sim', 's', 'yes', 'true', '1', 'x'].includes(norm(v));
  // "26/27", "26-27" e "2026/2027" viram "2026/27", para todas as abas usarem a mesma temporada.
  const season = v => {
    const s = String(v ?? '').trim();
    const m = s.match(/^(?:20)?(\d{2})\s*[\/-]\s*(?:20)?(\d{2})$/);
    return m ? `20${m[1]}/${m[2]}` : s;
  };
  const plural = (n, um, varios) => `${n} ${n === 1 ? um : varios}`;
  const ordinal = n => `${n}º`;
  const pad2 = n => String(n).padStart(2, '0');
  const RES_NOME = { V: 'Vitória', E: 'Empate', D: 'Derrota' };

  function fmtDate(v) {
    if (typeof v === 'number') {
      const d = new Date(Math.round((v - 25569) * 86400000));
      return d.toLocaleDateString('pt-BR', { timeZone: 'UTC' });
    }
    return String(v || '');
  }
  // Momento da estreia (ms UTC) a partir da coluna Data: aceita data do Sheets (com ou sem hora)
  // ou texto "06/11/2026 18:00". Sem hora, usa o horário de lançamento da série; o fuso é o da série.
  function quandoEstreia(v, serie) {
    if (v === '' || v == null) return null;
    const lanc = (serie && serie.lancamentos) || {};
    const off = (lanc.utc ?? -3) * 3600000;
    // Sem hora na planilha: usa o horário daquele dia da semana na agenda (ex.: domingo 15h, quarta 18h);
    // dia fora da agenda (episódio extra, agenda antiga) usa a "hora" da série ou 18h.
    const padrao = diaMs => {
      const hora = horaDoDia(lanc, new Date(diaMs).getUTCDay()) || lanc.hora || '18:00';
      const [hh, mm] = hora.split(':').map(Number);
      return diaMs + ((hh || 0) * 60 + (mm || 0)) * 60000 - off;
    };
    if (typeof v === 'number') {
      const ms = Math.round((v - 25569) * 86400000);
      return Number.isInteger(v) ? padrao(ms) : ms - off;
    }
    const m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\D+(\d{1,2})\s*[:h]\s*(\d{2})?)?/);
    if (!m) return null;
    const ano = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
    const dia = Date.UTC(ano, Number(m[2]) - 1, Number(m[1]));
    return m[4] != null ? dia + (Number(m[4]) * 60 + Number(m[5] || 0)) * 60000 - off : padrao(dia);
  }
  // Agenda da série: "dias" pode ser {"domingo":"15:00","quarta":"18:00"} (hora por dia)
  // ou a forma antiga ["terça","sexta"] com uma "hora" única. diaSemana null = primeira hora da agenda.
  const DIAS = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];
  function agendaDias(lanc) {
    const d = (lanc && lanc.dias) || [];
    const pares = Array.isArray(d) ? d.map(nome => [nome, lanc.hora || '18:00']) : Object.entries(d);
    return pares.map(([nome, hora]) => ({ i: DIAS.findIndex(x => norm(x) === norm(nome)), nome: DIAS.find(x => norm(x) === norm(nome)) || nome, hora: String(hora || '18:00') }))
      .filter(x => x.i >= 0);
  }
  function horaDoDia(lanc, diaSemana) {
    const lista = agendaDias(lanc);
    const achado = diaSemana == null ? lista[0] : lista.find(x => x.i === diaSemana);
    return achado ? achado.hora : (diaSemana == null && lanc && lanc.hora) || null;
  }
  const fmtHora = h => String(h).replace(/:00$/, 'h').replace(':', 'h');
  // Aceita 23, "23'", "45+2" ou "90 + 3"; ordem coloca acréscimos depois do minuto base.
  function parseMinute(v) {
    const m = String(v ?? '').replace(/\s|'/g, '').match(/^(\d{1,3})(?:\+(\d{1,2}))?$/);
    if (!m) return null;
    const base = Number(m[1]), extra = m[2] ? Number(m[2]) : 0;
    return { texto: extra ? `${base}+${extra}'` : `${base}'`, ordem: base + extra / 100 };
  }
  // Valores em euro: aceita número da planilha ou texto como "12 mi", "500 mil", "€ 1.200.000".
  function parseMoney(v) {
    if (typeof v === 'number') return v;
    let s = String(v ?? '').toLowerCase().replace(/€|eur|\s/g, '');
    if (!s) return null;
    const mult = /mi|m$/.test(s) ? 1e6 : /mil|k$/.test(s) ? 1e3 : 1;
    s = s.replace(/[a-z]/g, '');
    if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '');
    const n = Number(s.replace(',', '.'));
    return Number.isFinite(n) ? n * mult : null;
  }
  function fmtMoney(n) {
    if (n == null) return '—';
    if (n === 0) return 'Sem custo';
    const a = Math.abs(n), f = (x, d) => x.toLocaleString('pt-BR', { maximumFractionDigits: d });
    return a >= 1e6 ? `€ ${f(n / 1e6, 1)} mi` : a >= 1e3 ? `€ ${f(n / 1e3, 0)} mil` : `€ ${f(n, 0)}`;
  }
  function ytId(url) {
    const m = String(url || '').match(/(?:v=|youtu\.be\/|shorts\/|embed\/|live\/)([\w-]{11})/);
    return m ? m[1] : null;
  }
  const initials = (name, n = 2) => String(name || '').split(/\s+/).map(w => w[0] || '').join('').slice(0, n).toUpperCase();
  // Sigla do clube sem prefixos genéricos ("1. FC Nürnberg" -> "NÜR").
  const clubInitials = name => {
    const words = String(name || '').split(/\s+/).filter(w => !/^(\d+\.?|fc|vfl|sv|sc|spvgg|bsc|tsg|fsv|ssv|vfb|afc|cf|cd|ac|as|ec|se|club|clube)$/i.test(w));
    return (words[0] || name || '?').slice(0, 3).toUpperCase();
  };

  // Lê uma aba como lista de objetos, com chaves normalizadas (sem acento, minúsculas).
  function sheet(wb, name) {
    const key = wb.SheetNames.find(n => norm(n) === norm(name));
    if (!key) return [];
    return XLSX.utils.sheet_to_json(wb.Sheets[key], { defval: '' })
      .map(r => {
        const o = {};
        for (const k in r) o[norm(k)] = typeof r[k] === 'string' ? r[k].trim() : r[k];
        return o;
      })
      .filter(o => Object.values(o).some(v => v !== ''));
  }

  // Completa os episódios com os vídeos do canal: título, data e link vêm do YouTube
  // quando a planilha deixa esses campos vazios. Vídeo sem linha na planilha vira episódio novo.
  // Episódio 0 é a INTRO: aparece na lista antes do EP 01, mas não tem jogos nem entra na contagem.
  const isIntro = e => e.n === 0;
  const cleanTitle = t => String(t || '').split('|')[0].trim() || String(t || '');
  // Cada temporada recomeça no EP 01, então um episódio é identificado por temporada + número.
  const chaveEp = (temporada, n) => `${temporada}|${n}`;
  const ordemEp = (a, b) => String(a.temporada).localeCompare(String(b.temporada)) || a.n - b.n;
  // "2026/27" -> "2027/28" (quando a planilha ainda não cita a temporada nova).
  const proximaTemporada = t => { const m = String(t).match(/^(\d{4})\/(\d{2})$/); return m ? `${+m[1] + 1}/${pad2((+m[2] + 1) % 100)}` : ''; };
  // Linhas sem Temporada: herdam a da linha anterior; quando o número do episódio (ou do jogo)
  // volta a diminuir (EP 34 -> EP 01), é a temporada seguinte. Temporada preenchida sempre vence.
  function inferirTemporadas(linhas, numeroDe, explicitaDe, ordem) {
    let atual = ordem[0] || '', ultimo = null;
    return linhas.map(r => {
      const ex = explicitaDe(r), n = numeroDe(r);
      if (ex) atual = ex;
      else if (n != null && ultimo != null && n < ultimo) {
        const i = ordem.indexOf(atual);
        atual = ordem[i + 1] || proximaTemporada(atual) || atual;
      }
      if (n != null) ultimo = n;
      return atual;
    });
  }
  function mergeVideos(episodes, videos, ordem) {
    episodes.forEach(e => { e.k = chaveEp(e.temporada, e.n); });
    if (!videos || !Array.isArray(videos.videos)) return episodes;
    const byK = new Map(episodes.map(e => [e.k, e]));
    const porVideo = new Map(episodes.filter(e => ytId(e.link)).map(e => [ytId(e.link), e]));
    // Vídeo já ligado a um episódio da planilha (pelo link) diz a temporada; os outros seguem a ordem
    // de publicação, e o número voltando a diminuir marca a temporada seguinte.
    let temporada = ordem[0] || '', ultimo = null;
    // Vídeo sem "EP NN" no título entra se a planilha já tiver o link dele, ou se saiu depois do
    // último vídeo ligado: aí ele é o episódio seguinte (o site libera sem esperar a planilha).
    const ligadoMs = Math.max(0, ...videos.videos.filter(v => porVideo.has(v.id)).map(v => Date.parse(v.publicado) || 0));
    const lista = videos.videos.filter(v => v.id && (v.episodio != null || porVideo.has(v.id) || (ligadoMs && Date.parse(v.publicado) > ligadoMs)))
      .sort((a, b) => String(a.publicado || '').localeCompare(String(b.publicado || '')));
    lista.forEach(vid => {
      let v = vid, e = porVideo.get(v.id);
      if (e) { temporada = e.temporada; ultimo = e.n; }
      else if (v.episodio == null) {
        if (ultimo == null) return;
        ultimo += 1;
        e = byK.get(chaveEp(temporada, ultimo));
        if (e && ytId(e.link) && ytId(e.link) !== v.id) return;
        v = { ...v, episodio: ultimo };
      } else {
        if (ultimo != null && v.episodio < ultimo) temporada = ordem[ordem.indexOf(temporada) + 1] || proximaTemporada(temporada) || temporada;
        e = byK.get(chaveEp(temporada, v.episodio));
        ultimo = v.episodio;
      }
      if (!e) {
        e = { n: v.episodio, temporada, k: chaveEp(temporada, v.episodio), titulo: '', data: '', link: '', resumo: '' };
        byK.set(e.k, e);
      }
      if (!e.link) e.link = `https://www.youtube.com/watch?v=${v.id}`;
      if (!e.titulo) e.titulo = isIntro(e) ? cleanTitle(v.titulo).replace(/^hist[oó]rias em campo\s*[:\-–]\s*/i, '') : cleanTitle(v.titulo);
      if (!e.data && v.publicado) e.data = new Date(v.publicado).toLocaleDateString('pt-BR');
      if (v.publicado && e.videoMs == null) e.videoMs = Date.parse(v.publicado);
    });
    return [...byK.values()].sort(ordemEp);
  }

  // Liga da temporada pelos jogos dela (o campeonato de liga mais jogado): acompanha acesso e
  // rebaixamento sem precisar mudar a aba Clube. Sem jogos de liga, vale competicao_liga.
  function ligaDaTemporada(games, temporada) {
    const cont = new Map();
    games.filter(g => g.temporada === temporada && compTema(g.comp) === 'liga').forEach(g => cont.set(g.comp, (cont.get(g.comp) || 0) + 1));
    return [...cont.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] || '';
  }

  // ---------- modelo ----------
  function build(wb, extras) {
    const { videos, fotos, clubesJson, treinador, fotosCorpo, serie, series } = extras;
    const cfg = {};
    sheet(wb, 'Clube').forEach(r => { if (r.chave) cfg[norm(r.chave)] = r.valor; });

    const clube = String(cfg.clube || 'Meu clube');
    const liga = String(cfg.competicaoliga || '');

    // Temporadas citadas na planilha, em ordem; a primeira vale para linhas antigas sem Temporada.
    const linhasEp = sheet(wb, 'Episodios'), linhasJogos = sheet(wb, 'Jogos'), linhasTransf = sheet(wb, 'Transferencias');
    const ordem = [...new Set([...linhasEp, ...linhasJogos, ...linhasTransf].map(r => season(r.temporada))
      .concat(season(cfg.temporadaatual)).filter(Boolean))].sort();
    const primeiraTemporada = ordem[0] || '';
    const explicita = r => season(r.temporada);

    const tempEp = inferirTemporadas(linhasEp, r => num(r.episodio), explicita, ordem);
    const todosEpisodios = mergeVideos(linhasEp
      .map((r, i) => ({ n: num(r.episodio), temporada: tempEp[i], titulo: cleanTitle(r.titulo), data: fmtDate(r.data), estreia: quandoEstreia(r.data, serie), link: String(r.linkyoutube || ''), resumo: String(r.resumo || '') }))
      .filter(e => e.n != null)
      .sort(ordemEp), videos, ordem);

    // Anti-spoiler: um episódio só "existe" no site depois da estreia. Vale a Data (com hora) da aba
    // Episodios; sem Data, vale o vídeo já publicado no canal. Sem nenhum dos dois, fica escondido.
    const agora = Date.now();
    const liberado = e => isIntro(e) || (e.estreia != null ? e.estreia <= agora : e.videoMs != null && e.videoMs <= agora);
    const episodes = todosEpisodios.filter(liberado);
    const epsLiberados = new Set(episodes.map(e => e.k));
    const epOk = (temporada, ep) => ep == null || epsLiberados.has(chaveEp(temporada, ep));
    const aguardando = todosEpisodios.filter(e => !liberado(e));

    const tempJogos = inferirTemporadas(linhasJogos, r => num(r.episodio), explicita, ordem);
    const todosJogos = linhasJogos
      .map((r, i) => {
        const gp = num(r.golspro), gc = num(r.golscontra), ep = num(r.episodio), temporada = tempJogos[i];
        return {
          id: num(r.jogo), ep, temporada, k: chaveEp(temporada, ep),
          comp: String(r.competicao || ''), rodada: r.rodada, adv: String(r.adversario || ''),
          casa: norm(r.local) !== 'fora', gp, gc,
          res: gp == null || gc == null ? null : gp > gc ? 'V' : gp === gc ? 'E' : 'D',
          gols: []
        };
      })
      .filter(g => g.id != null);
    const games = todosJogos
      .filter(g => g.res && epOk(g.temporada, g.ep))
      .sort((a, b) => String(a.temporada).localeCompare(String(b.temporada)) || a.id - b.id);

    // Gols apontam para o número do jogo. Se a numeração dos jogos segue de uma temporada para a
    // outra (recomendado), o número basta; se recomeçar, vale a Temporada da aba Gols (ou a ordem das linhas).
    // Só o número que aparece em mais de um jogo precisa da temporada: um número repetido por engano
    // não pode desligar os gols de todos os outros jogos.
    const contaId = new Map();
    todosJogos.forEach(g => contaId.set(String(g.id), (contaId.get(String(g.id)) || 0) + 1));
    const idsRepetidos = [...contaId.values()].some(c => c > 1);
    const chaveJogo = (temporada, id) => (contaId.get(String(id)) || 0) > 1 ? `${temporada}#${id}` : String(id);
    const byId = new Map(games.map(g => [chaveJogo(g.temporada, g.id), g]));
    // Jogos de episódios que ainda não estrearam: os gols deles ficam escondidos sem gerar aviso.
    const jogosOcultos = new Set(todosJogos.filter(g => !epOk(g.temporada, g.ep)).map(g => chaveJogo(g.temporada, g.id)));
    const warnings = [];
    const linhasGols = sheet(wb, 'Gols');
    const tempGols = idsRepetidos ? inferirTemporadas(linhasGols, r => num(r.jogo), explicita, ordem) : [];
    linhasGols.forEach((r, i) => {
      const kj = chaveJogo(tempGols[i], num(r.jogo));
      const g = byId.get(kj);
      if (!g) { if (r.autor && !jogosOcultos.has(kj)) warnings.push(`Gol de ${r.autor} aponta para o jogo ${r.jogo}, que não existe na aba Jogos.`); return; }
      if (r.autor) g.gols.push({ autor: String(r.autor), assist: String(r.assistencia || ''), minuto: parseMinute(r.minuto) });
    });
    // Número de jogo menor que o anterior na mesma temporada costuma ser erro de digitação.
    const ultimoId = new Map();
    todosJogos.forEach(g => {
      const u = ultimoId.get(g.temporada);
      if (u != null && Number(g.id) <= u) warnings.push(`Jogo ${g.id} (${g.adv}) está fora da sequência: vem depois do jogo ${u} na aba Jogos. Confira o número.`);
      ultimoId.set(g.temporada, Math.max(u ?? -Infinity, Number(g.id)));
    });
    games.forEach(g => {
      g.gols.sort((a, b) => (a.minuto ? a.minuto.ordem : 999) - (b.minuto ? b.minuto.ordem : 999));
      if (g.gols.length !== g.gp) warnings.push(`Jogo ${g.id} (${g.adv}): placar com ${plural(g.gp, 'gol', 'gols')}, mas ${g.gols.length} registrado(s) na aba Gols.`);
    });

    // Classificação por temporada + episódio (M.tables usa a chave "2026/27|10").
    const tables = new Map();
    const linhasTab = sheet(wb, 'Classificacao');
    // A aba Classificação costuma ter só a tabela mais recente: sem Temporada, as últimas linhas são
    // da temporada mais nova da aba Episodios, e cada vez que o episódio "volta" (lendo de baixo
    // para cima) é a temporada anterior.
    const ultimaTemporadaEp = todosEpisodios.map(e => e.temporada).filter(Boolean).sort().pop() || primeiraTemporada;
    const tempTab = (() => {
      let atual = ultimaTemporadaEp, depois = null;
      return [...linhasTab].reverse().map(r => {
        const ex = explicita(r), n = num(r.episodio);
        if (ex) atual = ex;
        else if (n != null && depois != null && n > depois) atual = ordem[ordem.indexOf(atual) - 1] || atual;
        if (n != null) depois = n;
        return atual;
      }).reverse();
    })();
    const tableEps = [];
    linhasTab.forEach((r, i) => {
      const ep = num(r.episodio), temporada = tempTab[i], k = chaveEp(temporada, ep);
      if (ep == null || !r.time || !epOk(temporada, ep)) return;
      const row = { pos: num(r.posicao), time: String(r.time), j: num(r.j) || 0, v: num(r.v) || 0, e: num(r.e) || 0, d: num(r.d) || 0, gp: num(r.gp) || 0, gc: num(r.gc) || 0 };
      row.pts = row.v * 3 + row.e;
      row.sg = row.gp - row.gc;
      if (!tables.has(k)) { tables.set(k, []); tableEps.push({ temporada, n: ep, k }); }
      tables.get(k).push(row);
    });
    tables.forEach(t => t.sort((a, b) => (a.pos ?? 99) - (b.pos ?? 99)));
    tableEps.sort(ordemEp);
    // Classificação de um episódio sem nenhum jogo nele: provavelmente o Episodio dos jogos está trocado.
    tableEps.forEach(x => {
      if (!games.some(g => g.k === x.k)) warnings.push(`Classificacao: o EP ${pad2(x.n)} (${x.temporada}) tem tabela, mas nenhum jogo na aba Jogos com Episodio ${x.n} e Temporada ${x.temporada}. Confira a coluna Episodio dos jogos.`);
    });

    // Escudos e estádios: aba Clubes (se existir) tem prioridade sobre o que a automação encontrou.
    const clubes = new Map();
    Object.entries((clubesJson && clubesJson.clubes) || {}).forEach(([k, v]) => clubes.set(norm(k), { escudo: v.escudo || '', estadio: v.estadio || '' }));
    // Link de página (ex.: artigo da Wikipédia) não é imagem: nesse caso vale o escudo da automação.
    const ehImagem = u => /\.(png|jpe?g|svg|webp|gif)(\?|$)|special:filepath|upload\.wikimedia|gstatic|googleusercontent|ytimg/i.test(u) && !/wikipedia\.org\/wiki\//i.test(u);
    sheet(wb, 'Clubes').forEach(r => {
      if (!r.clube) return;
      const atual = clubes.get(norm(r.clube)) || {};
      const escudo = String(r.escudo || '').trim();
      if (escudo && !ehImagem(escudo)) warnings.push(`Clubes: o escudo do ${r.clube} é um link de página, não de imagem. Use o link direto da imagem ou deixe vazio.`);
      clubes.set(norm(r.clube), { escudo: (ehImagem(escudo) ? escudo : '') || atual.escudo || '', estadio: String(r.estadio || '') || atual.estadio || '' });
    });
    const competicoes = new Map(Object.entries((clubesJson && clubesJson.competicoes) || {}).map(([k, v]) => [norm(k), v.logo || '']));

    const fotosMap = new Map(Object.entries(fotos || {}).map(([k, v]) => [norm(k), String(v || '')]));
    const fotosCorpoMap = new Map(Object.entries(fotosCorpo || {}).map(([k, v]) => [norm(k), String(v || '')]));
    // Chegada/Saida: "episódio-temporada" (ex.: "1-2027/28", padrão a partir da 2ª temporada) ou só o
    // número do episódio (temporada vem da coluna Temporada, da transferência ou é a primeira).
    // O Sheets às vezes converte "1/10" em data (número grande).
    const epTemp = (v, jogador, coluna) => {
      if (v === '' || v == null) return { n: null, temporada: '' };
      const m = String(v).trim().match(/^(?:ep\s*)?(\d{1,3})\s*[-–—(]\s*((?:20)?\d{2}\s*[\/-]\s*(?:20)?\d{2})\)?$/i);
      if (m) return { n: Number(m[1]), temporada: season(m[2].replace(/\s/g, '')) };
      const n = num(v);
      if (n != null && n < 1000) return { n, temporada: '' };
      warnings.push(`Elenco: ${jogador} tem "${v}" em ${coluna}. Use episódio-temporada (ex.: 1-2027/28) ou só o número do episódio.`);
      return { n: null, temporada: '' };
    };
    // Situacao: "Emprestado" ou saída ("Vendido", "Saiu", "Dispensado"...). Saida preenchida sem situação = saiu.
    const situacao = r => {
      const n = norm(r.situacao), label = String(r.situacao || '').trim();
      if (n.startsWith('empre')) return { situacao: 'emprestado', situacaoLabel: label };
      if (/^(vend|saiu|transf|dispens|liber|aposent|rescin)/.test(n) || (!n && String(r.saida ?? '').trim() !== '')) return { situacao: 'saiu', situacaoLabel: label || 'Saiu' };
      return { situacao: '', situacaoLabel: '' };
    };
    // Origem: "Base" (cria da base), "Contratação" (reforço) ou vazio/"Elenco inicial".
    const origemTipo = v => { const n = norm(v); return n.startsWith('base') ? 'base' : /^(contrat|reforc|emprest)/.test(n) ? 'reforco' : ''; };

    // Temporada de cada transferência (coluna Temporada; vazia segue a ordem das linhas).
    const tempTransf = inferirTemporadas(linhasTransf, r => num(r.episodio), explicita, ordem);
    // Temporada da chegada no Elenco: coluna Temporada (opcional); senão a da transferência de chegada
    // do jogador; senão a primeira temporada (elenco inicial e base antiga).
    const chegadaTransf = new Map();
    linhasTransf.forEach((r, i) => { if (r.jogador && !norm(r.tipo).startsWith('sa')) chegadaTransf.set(norm(r.jogador), tempTransf[i]); });

    // Elenco = jogadores do elenco atual (até o último episódio).
    const elenco = new Map();
    sheet(wb, 'Elenco').forEach(r => {
      // Reforço ou cria da base que chega num episódio ainda não lançado só aparece depois da estreia.
      if (!r.jogador) return;
      const ch = epTemp(r.chegada, r.jogador, 'Chegada'), sa = epTemp(r.saida, r.jogador, 'Saida');
      const chegada = ch.n;
      const chegadaTemp = ch.temporada || season(r.temporada) || chegadaTransf.get(norm(r.jogador)) || primeiraTemporada;
      if (chegada != null && !epOk(chegadaTemp, chegada)) return;
      // Saída marcada num episódio que ainda não estreou: até lá o jogador segue no clube.
      const saidaFutura = sa.n != null && sa.temporada && !epOk(sa.temporada, sa.n);
      const sit = saidaFutura ? { situacao: '', situacaoLabel: '' } : situacao(r);
      elenco.set(norm(r.jogador), {
        nome: String(r.jogador), pos: String(r.posicao || ''), nac: String(r.nacionalidade || ''),
        origem: origemTipo(r.origem), chegada, chegadaTemp, saida: saidaFutura ? null : sa.n, saidaTemp: saidaFutura ? '' : sa.temporada,
        ...sit, situacaoManual: !!sit.situacao, doElenco: true, foto: String(r.foto || '').trim() || fotosMap.get(norm(r.jogador)) || '', fotoReserva: fotosMap.get(norm(r.jogador)) || ''
      });
    });

    // Transferências: chegadas e saídas por temporada.
    // Posição, país e foto vêm da própria aba se existirem; senão, do Elenco.
    const transfers = linhasTransf
      .map((r, i) => {
        const ep = num(r.episodio), e = elenco.get(norm(r.jogador)) || {};
        return {
          temporada: tempTransf[i], ep,
          tipo: norm(r.tipo).startsWith('sa') ? 'saida' : 'chegada',
          jogador: String(r.jogador || ''), pos: String(r.posicao || e.pos || ''), idade: num(r.idade), nac: String(r.nacionalidade || e.nac || ''),
          clube: String(r.clube || ''), valor: parseMoney(r.valor), valorTexto: String(r.valor ?? ''), obs: String(r.observacao || ''),
          foto: String(r.foto || '').trim() || e.foto || fotosMap.get(norm(r.jogador)) || '', fotoReserva: e.fotoReserva || fotosMap.get(norm(r.jogador)) || ''
        };
      })
      .filter(t => {
        if (!epOk(t.temporada, t.ep)) return false; // transferência de episódio ainda não lançado
        if (!t.jogador) warnings.push(`Transferências: há uma ${t.tipo === 'saida' ? 'saída' : 'chegada'}${t.ep != null ? ` do EP ${t.ep}` : ''}${t.clube ? ` (${t.clube})` : ''} sem o nome do jogador.`);
        return t.jogador;
      })
      .sort((a, b) => String(a.temporada).localeCompare(String(b.temporada)) || (a.ep ?? 0) - (b.ep ?? 0));

    // Cada transferência, em ordem de episódio, atualiza a situação do jogador (reforço, emprestado, vendido).
    // A coluna Situacao do Elenco, quando preenchida, tem a palavra final.
    // Temporada escrita na Observação da saída ("Sai na temporada 27/28"). Enquanto essa temporada não
    // estiver no ar (nenhum episódio dela lançado), o jogador segue no elenco; quando ela começa, sai.
    const temporadaNoAr = episodes.filter(e => !isIntro(e)).map(e => e.temporada).filter(Boolean).sort().pop() || season(cfg.temporadaatual) || primeiraTemporada;
    const temporadaDaSaida = t => {
      const m = t.obs.match(/(?:\d{2}|\d{4})\s*[\/-]\s*\d{2,4}/);
      const alvo = m ? season(m[0]) : '';
      return alvo && alvo > t.temporada ? alvo : '';
    };
    const saidaFutura = t => { const alvo = temporadaDaSaida(t); return alvo && alvo > temporadaNoAr ? alvo : ''; };
    transfers.forEach(t => {
      const k = norm(t.jogador);
      const p = elenco.get(k) || { nome: t.jogador, pos: t.pos, nac: t.nac, origem: '', situacao: '', situacaoLabel: '', foto: t.foto };
      if (!p.pos) p.pos = t.pos;
      if (!p.nac) p.nac = t.nac;
      if (!p.foto) p.foto = t.foto;
      if (t.tipo === 'chegada') {
        if (!p.origem) p.origem = 'reforco';
        if (p.chegada == null) { p.chegada = t.ep; p.chegadaTemp = t.temporada; }
        if (!p.chegadaTemp) p.chegadaTemp = t.temporada;
        if (!p.situacaoManual) { p.situacao = ''; p.situacaoLabel = ''; p.saida = null; p.saidaTemp = ''; } // voltou ao clube
      } else if (saidaFutura(t)) {
        // Venda fechada para outra temporada: segue no elenco até lá (ex.: "Sai na temporada 27/28").
        p.saidaFutura = saidaFutura(t);
        p.destinoFuturo = t.clube;
      } else if (!p.situacaoManual) {
        const emprestimo = norm(t.obs).startsWith('empre');
        // Venda combinada antes para uma temporada que já começou: a saída conta a partir dela.
        const adiada = temporadaDaSaida(t);
        p.situacao = emprestimo ? 'emprestado' : 'saiu';
        p.situacaoLabel = emprestimo ? 'Emprestado' : t.valor ? 'Vendido' : 'Saiu';
        p.saida = adiada ? null : t.ep;
        p.saidaTemp = adiada || t.temporada;
        if (adiada) p.destinoFuturo = t.clube;
      }
      elenco.set(k, p);
    });

    // Conferência do Elenco: dados faltando em quem está no clube, e autores de gols/assistências
    // que não aparecem nem no Elenco nem nas Transferências (nome digitado diferente ou linha apagada).
    elenco.forEach(p => {
      if (!p.doElenco || p.situacao === 'saiu') return;
      const faltam = [!p.pos && 'posição', !p.nac && 'nacionalidade'].filter(Boolean);
      if (faltam.length) warnings.push(`Elenco: ${p.nome} está sem ${faltam.join(' e ')}.`);
    });
    const semCadastro = new Set();
    games.forEach(g => g.gols.forEach(x => [x.autor, x.assist].forEach(n => {
      if (n && !isOwnGoal(n) && !elenco.has(norm(n))) semCadastro.add(n);
    })));
    semCadastro.forEach(n => warnings.push(`Gols: ${n} aparece em gols ou assistências, mas não está no Elenco nem nas Transferências.`));

    const recordes = sheet(wb, 'Recordes').map(r => ({
      chave: norm(r.chave), titulo: String(r.recorde || r.chave), valor: num(r.valor),
      detentor: String(r.detentor || ''), quando: String(r.quando || ''), obs: String(r.observacao || ''), confirmado: sim(r.confirmado)
    }));
    // Metas: Imagem (arquivo em assets/metas/ ou link), Atual/Alvo para a barra de progresso e Temporada opcionais.
    // Tipo "Regra" = regra da carreira (sem status). Chave liga contagens automáticas (ex.: sulamericanos).
    const metas = sheet(wb, 'Metas').map(r => ({
      meta: String(r.meta || ''), status: String(r.status || 'Em andamento'), obs: String(r.observacao || ''),
      imagem: String(r.imagem || ''), atual: num(r.atual), alvo: num(r.alvo), temporada: season(r.temporada),
      regra: norm(r.tipo).startsWith('regra'), chave: norm(r.chave)
    })).filter(m => m.meta);
    const titulos = sheet(wb, 'Titulos').map(r => ({ temporada: season(r.temporada), comp: String(r.competicao || ''), obs: String(r.observacao || '') })).filter(t => t.comp);

    // Temporada atual = a mais recente com episódio já lançado. Assim o site só muda de temporada
    // quando o EP 01 dela estreia, mesmo que a aba Clube já diga a temporada nova.
    const comEpisodio = episodes.filter(e => !isIntro(e)).map(e => e.temporada).filter(Boolean).sort();
    const temporadaAtual = comEpisodio[comEpisodio.length - 1] || season(cfg.temporadaatual) || primeiraTemporada;
    const seasons = [...new Set([...episodes.map(e => e.temporada), ...games.map(g => g.temporada), ...transfers.map(t => t.temporada), temporadaAtual].filter(Boolean))]
      .filter(s => s <= temporadaAtual).sort();
    // Nome, logo, chamada e agenda vêm da série (dados/series.json).
    const temporadaInfo = serie || {};
    // De onde vêm a campanha e os gols pró/contra do Início: "tabela" (classificação do jogo,
    // inclui partidas não gravadas) ou "jogos" (só as partidas registradas na aba Jogos).
    const campanhaFonte = norm(cfg.campanhafonte) === 'jogos' ? 'jogos' : 'tabela';

    return {
      cfg, clube, liga: ligaDaTemporada(games, temporadaAtual) || liga, episodes, games, tables, tableEps, elenco, fotosMap, fotosCorpoMap, clubes, competicoes, transfers, treinador,
      recordes, metas, titulos, seasons, temporadaAtual, temporadaInfo, campanhaFonte, serie: serie || {}, series: series || [], aguardando, warnings,
      // A tabela pode ter só os primeiros colocados; o gráfico usa o total da liga.
      totalTimes: num(cfg.totaltimes) ?? 18,
      zonas: {
        acesso: num(cfg.zonaacesso) ?? 2,
        playoff: num(cfg.zonaplayoffacesso) ?? 3,
        playoffReb: num(cfg.zonaplayoffrebaixamento) ?? 16,
        reb: num(cfg.zonarebaixamento) ?? 17,
        champions: num(cfg.zonachampions) ?? 4,
        europa: num(cfg.zonaeuropaleague) ?? 5,
        conference: num(cfg.zonaconference) ?? 6
      }
    };
  }

  // ---------- estatísticas ----------
  function playerStats(M, games) {
    const m = new Map();
    const get = name => {
      const k = norm(name);
      if (!m.has(k)) m.set(k, { ...(M.elenco.get(k) || { nome: name, pos: '', nac: '', origem: '', situacao: '', foto: M.fotosMap.get(k) || '' }), g: 0, a: 0 });
      return m.get(k);
    };
    games.forEach(g => g.gols.forEach(x => {
      if (!isOwnGoal(x.autor)) get(x.autor).g++;
      if (x.assist) get(x.assist).a++;
    }));
    return m;
  }

  function streak(games, ok) {
    let cur = 0, max = 0, start = 0, best = null;
    games.forEach((g, i) => {
      if (ok(g)) {
        if (cur === 0) start = i;
        cur++;
        if (cur > max) { max = cur; best = [games[start], games[i]]; }
      } else cur = 0;
    });
    return { max, cur, best };
  }

  const scoreline = (M, g) => g.casa ? `${M.clube} ${g.gp} x ${g.gc} ${g.adv}` : `${g.adv} ${g.gc} x ${g.gp} ${M.clube}`;
  // "EP 3 ao 5"; com mais de uma temporada, diz qual ("EP 3 ao 5 · 2026/27" ou "EP 30 (2026/27) ao EP 2 (2027/28)").
  function rangeLabel(best, M) {
    if (!best) return '';
    const [a, b] = best, multi = M && M.seasons.length > 1;
    if (multi && a.temporada !== b.temporada) return `EP ${a.ep} (${a.temporada}) ao EP ${b.ep} (${b.temporada})`;
    const base = a.ep === b.ep ? `EP ${a.ep}` : `EP ${a.ep} ao ${b.ep}`;
    return multi ? `${base} · ${a.temporada}` : base;
  }

  function topBy(map, key) {
    let top = null;
    map.forEach(p => { if (p[key] > 0 && (!top || p[key] > top[key])) top = p; });
    return top;
  }

  // Valor atual da carreira para cada chave de recorde.
  function careerRecords(M) {
    const out = {};
    const w = streak(M.games, g => g.res === 'V');
    out.seqvitorias = { valor: w.max, label: rangeLabel(w.best, M), atual: w.cur };
    const u = streak(M.games, g => g.res !== 'D');
    out.invencibilidade = { valor: u.max, label: rangeLabel(u.best, M), atual: u.cur };

    let goleada = null;
    M.games.forEach(g => {
      if (g.res !== 'V') return;
      const s = g.gp - g.gc;
      if (!goleada || s > goleada.gp - goleada.gc || (s === goleada.gp - goleada.gc && g.gp > goleada.gp)) goleada = g;
    });
    out.maiorgoleada = { valor: goleada ? goleada.gp - goleada.gc : 0, label: goleada ? `${scoreline(M, goleada)} · EP ${goleada.ep}${M.seasons.length > 1 ? ` · ${goleada.temporada}` : ''}` : '' };

    let bestG = null, bestA = null;
    M.seasons.forEach(s => {
      const st = playerStats(M, M.games.filter(g => g.temporada === s));
      const tg = topBy(st, 'g'), ta = topBy(st, 'a');
      if (tg && (!bestG || tg.g > bestG.p.g)) bestG = { p: tg, s };
      if (ta && (!bestA || ta.a > bestA.p.a)) bestA = { p: ta, s };
    });
    out.golstemporada = { valor: bestG ? bestG.p.g : 0, label: bestG ? `${bestG.p.nome} · ${bestG.s}` : '' };
    out.assisttemporada = { valor: bestA ? bestA.p.a : 0, label: bestA ? `${bestA.p.nome} · ${bestA.s}` : '' };

    const all = topBy(playerStats(M, M.games), 'g');
    out.artilheirohistorico = { valor: all ? all.g : 0, label: all ? all.nome : '' };
    out.titulos = { valor: M.titulos.length, label: M.titulos.length ? M.titulos.map(t => t.comp).join(', ') : 'Nenhum ainda' };
    return out;
  }

  function recordStatus(real, carreira) {
    if (real == null) return { pct: 0, texto: 'Recorde real a definir na planilha', quebrado: false };
    if (carreira > real) return { pct: 100, texto: 'Recorde quebrado!', quebrado: true };
    if (carreira === real) return { pct: 100, texto: 'Recorde igualado! Falta 1 para quebrar', quebrado: false };
    const falta = real - carreira + 1;
    return { pct: real > 0 ? Math.round(carreira / real * 100) : 0, texto: `Faltam ${falta} para quebrar`, quebrado: false };
  }

  // Linha do clube na classificação de um episódio (chave "temporada|episódio").
  function clubRow(M, k) {
    const t = M.tables.get(k);
    return t ? t.find(r => norm(r.time) === norm(M.clube)) : null;
  }
  // Última classificação registrada numa temporada.
  const ultimaTabela = (M, temporada) => M.tableEps.filter(x => x.temporada === temporada).pop() || null;
  // Temporada escolhida no seletor (vale para Episódios, Metas, Jogos, Jogadores e Transferências).
  // "todas" só onde faz sentido; começa sempre na temporada atual.
  function temporadaEscolhida(M, aceitaTodas = true) {
    const t = ui.temporada;
    if (t === 'todas' && aceitaTodas) return 'todas';
    return M.seasons.includes(t) ? t : M.temporadaAtual;
  }

  // ---------- componentes ----------
  const clubInfo = (M, name) => M.clubes.get(norm(name)) || {};
  // Escudo com sigla por baixo: se a imagem não existir ou falhar, fica a sigla.
  function crest(M, name, cls = '') {
    const c = clubInfo(M, name);
    const img = c.escudo ? `<img src="${esc(c.escudo)}" alt="" loading="lazy" referrerpolicy="no-referrer" onerror="this.remove()">` : '';
    return `<span class="escudo-clube ${cls}" title="${esc(name)}" aria-hidden="true"><i>${esc(clubInitials(name))}</i>${img}</span>`;
  }
  function compLogo(M, comp) {
    const url = M.competicoes.get(norm(comp));
    return url ? `<img class="logo-comp" src="${esc(url)}" alt="" loading="lazy" referrerpolicy="no-referrer" onerror="this.remove()">` : '';
  }
  // Foto da EA quando existe; sem foto (ou se a imagem falhar) ficam as iniciais.
  // Se o link da coluna Foto falhar (sites que bloqueiam imagens em outros sites), usa a foto
  // salva no site (fotos.json); se não houver, ficam as iniciais.
  function avatar(p, cls = '') {
    const reserva = p.fotoReserva && p.fotoReserva !== p.foto ? ` data-reserva="${esc(p.fotoReserva)}"` : '';
    const img = p.foto ? `<img src="${esc(p.foto)}"${reserva} alt="" loading="lazy" referrerpolicy="no-referrer" onerror="if(this.dataset.reserva){this.src=this.dataset.reserva;this.removeAttribute('data-reserva')}else{this.remove()}">` : '';
    return `<span class="avatar ${cls}" aria-hidden="true">${esc(initials(p.nome || p.jogador))}${img}</span>`;
  }
  const rodadaLabel = g => g.rodada === '' ? '' : (num(g.rodada) != null ? `Rodada ${g.rodada}` : esc(g.rodada));
  function golsLista(g) {
    return g.gols.length ? `<ul class="gols-lista">${g.gols.map(x => `<li><span class="ic-gol"></span>${x.minuto ? `<span class="min">${x.minuto.texto}</span>` : ''}${esc(x.autor)}${x.assist ? ` <small>assist. ${esc(x.assist)}</small>` : ''}</li>`).join('')}</ul>` : '';
  }

  // Jogo compacto (dentro do card do episódio).
  function gameCard(M, g) {
    const home = g.casa ? M.clube : g.adv, away = g.casa ? g.adv : M.clube;
    const hs = g.casa ? g.gp : g.gc, as = g.casa ? g.gc : g.gp;
    const rodada = rodadaLabel(g);
    return `<div class="jogo">
      <div class="jogo-meta">${esc(g.comp)}${rodada ? ' · ' + rodada : ''}</div>
      <div class="placar">
        <span class="time ${g.casa ? 'eu' : ''}">${esc(home)} ${crest(M, home, 'mini')}</span>
        <span class="gols">${hs}<i> x </i>${as}</span>
        <span class="time ${g.casa ? '' : 'eu'}">${crest(M, away, 'mini')} ${esc(away)}</span>
        <span class="res res-${g.res}" title="${RES_NOME[g.res]}">${g.res}</span>
      </div>${golsLista(g)}
    </div>`;
  }

  // Tema visual do card pelo nome do campeonato: liga, copa, europa ou padrão.
  function compTema(comp) {
    const n = norm(comp);
    if (/champions|europa|conference|uefa/.test(n)) return 'europa';
    if (/pokal|copa|cup|taca|supercup|supercopa/.test(n)) return 'copa';
    if (/liga|bundesliga|league|serie|division/.test(n)) return 'liga';
    return 'padrao';
  }

  // Jogo completo (página Jogos): escudos, estádio, campeonato e resultado.
  function matchCard(M, g) {
    const home = g.casa ? M.clube : g.adv, away = g.casa ? g.adv : M.clube;
    const hs = g.casa ? g.gp : g.gc, as = g.casa ? g.gc : g.gp;
    const estadio = clubInfo(M, home).estadio;
    const rodada = rodadaLabel(g);
    return `<article class="card partida borda-${g.res} tema-${compTema(g.comp)}">
      <div class="partida-meta">${compLogo(M, g.comp)}<span>${esc(g.comp)}${rodada ? ' · ' + rodada : ''}</span><span class="res-texto res-${g.res}-texto">${RES_NOME[g.res]}</span></div>
      <div class="partida-placar">
        <div class="lado ${g.casa ? 'eu' : ''}">${crest(M, home, 'grande')}<span>${esc(home)}</span></div>
        <div class="centro"><strong>${hs}<i>x</i>${as}</strong></div>
        <div class="lado ${g.casa ? '' : 'eu'}">${crest(M, away, 'grande')}<span>${esc(away)}</span></div>
      </div>
      <div class="partida-local">${g.casa ? 'Em casa' : 'Fora de casa'}${estadio ? ` · ${esc(estadio)}` : ''}</div>
      ${golsLista(g)}
    </article>`;
  }

  function episodeCard(M, e) {
    const id = ytId(e.link);
    const intro = isIntro(e);
    const pad = pad2(e.n);
    const thumb = id
      ? `<a class="ep-thumb" href="${esc(e.link)}" target="_blank" rel="noopener"><img src="https://i.ytimg.com/vi/${id}/maxresdefault.jpg" alt="Miniatura ${intro ? 'da intro' : `do episódio ${e.n}`}" loading="lazy" onload="if(this.naturalWidth<200)this.src='https://i.ytimg.com/vi/${id}/mqdefault.jpg'" onerror="this.onerror=null;this.src='https://i.ytimg.com/vi/${id}/mqdefault.jpg'"><span class="play">▶ Assistir</span></a>`
      : `<div class="ep-thumb"><span class="ep-num">${intro ? 'INTRO' : `EP ${pad}`}</span>${e.link ? '' : '<span class="play">Vídeo em breve</span>'}</div>`;
    const games = M.games.filter(g => g.k === e.k);
    const me = clubRow(M, e.k);
    const prevEp = M.tableEps.filter(x => x.temporada === e.temporada && x.n < e.n).pop();
    const prev = prevEp ? clubRow(M, prevEp.k) : null;
    const delta = me && prev ? prev.pos - me.pos : 0;
    const pos = me ? `<span class="ep-pos">Fim do episódio: <b>${ordinal(me.pos)} lugar</b> · ${me.pts} pts${delta ? ` <span class="delta ${delta > 0 ? 'sobe' : 'desce'}">${delta > 0 ? '▲' : '▼'}${Math.abs(delta)}</span>` : ''}</span>` : '';
    // Resultados escondidos por padrão: quem ainda não assistiu não leva spoiler.
    const resultados = games.length || pos
      ? `<details class="spoiler"><summary><span>Mostrar resultados do episódio</span><small>${plural(games.length, 'jogo', 'jogos')} · contém spoilers</small></summary>
          <div class="jogos">${games.map(g => gameCard(M, g)).join('')}</div>${pos}
        </details>`
      : (intro ? '' : '<p class="mudo">Sem jogos registrados.</p>');
    return `<article class="card ep" id="ep-${esc(String(e.temporada).replace(/\D/g, ''))}-${e.n}">
      ${thumb}
      <div>
        <div class="ep-cabecalho"><small>${intro ? 'INTRO' : `EPISÓDIO ${pad}`}${e.temporada ? ' · ' + esc(e.temporada) : ''}</small><h3>${esc(e.titulo || (intro ? 'Intro da série' : `Episódio ${pad}`))}</h3></div>
        ${e.data ? `<div class="ep-data">Lançado em ${esc(e.data)}</div>` : ''}
        ${e.resumo ? `<p class="ep-resumo">${esc(e.resumo)}</p>` : ''}
        ${resultados}
      </div>
    </article>`;
  }

  // Tabela no estilo do jogo: faixas de Acesso / Mata-mata / Rebaixamento.
  function tableCard(M) {
    const ult = ultimaTabela(M, M.temporadaAtual);
    if (!ult) return '<div class="card"><h3>Classificação</h3><p class="mudo">A tabela aparece quando houver classificação na planilha.</p></div>';
    const ep = ult.n, z = M.zonas, table = M.tables.get(ult.k);
    // Segunda divisão: acesso no topo. Primeira divisão: vagas europeias (aba Clube pode ajustar
    // zona_champions, zona_europa_league e zona_conference).
    const segunda = /^2\.|zweite|segunda|serie b|championship|ligue 2|segunda division/i.test(M.liga);
    const topo = segunda
      ? pos => pos <= z.acesso ? 'Acesso' : pos === z.playoff ? 'Mata-mata: acesso' : ''
      : pos => pos <= z.champions ? 'Champions League' : pos <= z.europa ? 'Europa League' : pos <= z.conference ? 'Conference League' : '';
    const zona = pos => topo(pos) || (pos >= z.reb ? 'Rebaixamento' : pos === z.playoffReb ? 'Mata-mata: rebaixamento' : '');
    let ultimaZona = null;
    const rows = table.map((r, i) => {
      const zn = zona(r.pos), prev = table[i - 1];
      let sep = '';
      if (zn !== ultimaZona) { sep = `<tr class="fc-zona"><td colspan="10">${esc(zn)}</td></tr>`; ultimaZona = zn; }
      else if (prev && r.pos - prev.pos > 1) sep = '<tr class="fc-zona"><td colspan="10">…</td></tr>';
      return `${sep}<tr class="${norm(r.time) === norm(M.clube) ? 'eu' : ''}" data-pos="${r.pos}">
        <td class="pos">${r.pos}</td><td class="esq"><span class="fc-clube">${crest(M, r.time, 'mini')}${esc(r.time)}</span></td>
        <td>${r.j}</td><td>${r.v}</td><td>${r.e}</td><td>${r.d}</td><td>${r.gp}</td><td>${r.gc}</td><td>${r.sg > 0 ? '+' : ''}${r.sg}</td><td class="pts">${r.pts}</td></tr>`;
    }).join('');
    return `<div class="tabela-fc">
      <div class="fc-topo">${compLogo(M, M.liga)}<b>${esc(M.liga || 'Classificação')}</b><span>${esc(M.temporadaAtual)} · fim do EP ${pad2(ep)}</span></div>
      <div class="fc-scroll" data-ate="6"><table>
        <thead><tr><th>Pos</th><th class="esq">Clube</th><th>J</th><th>V</th><th>E</th><th>D</th><th>GP</th><th>GS</th><th>SG</th><th>Pts</th></tr></thead>
        <tbody>${rows}</tbody>
      </table></div>
    </div>`;
  }

  // Ícones do card do craque: bola (gols) e chuteira (assistências).
  const ICONE_BOLA = '<svg class="craque-icone" viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="10" fill="#fff"/><path d="M12 7.6l4.2 3-1.6 4.9H9.4l-1.6-4.9z" fill="#0b2914"/><path d="M12 7.6V2.2M16.2 10.6l5-1.7M14.6 15.5l3.2 4.4M9.4 15.5l-3.2 4.4M7.8 10.6l-5-1.7" stroke="#0b2914" stroke-width="1.4" fill="none"/><circle cx="12" cy="12" r="10" fill="none" stroke="#0b2914" stroke-width="1.2"/></svg>';
  const ICONE_CHUTEIRA = '<svg class="craque-icone" viewBox="0 0 24 24" aria-hidden="true"><path d="M3 16.2V13c0-.8.6-1.4 1.4-1.4h3l1.9-5.2c.2-.6.8-1 1.4-1h2.6c.9 0 1.5.8 1.3 1.6l-.4 1.8 4.6 2.2c1.9.9 3.2 2.1 3.2 3.9v1.3z" fill="#fff"/><path d="M10.6 8.6l2.4.9M10 10.4l2.4.9M9.4 12.2l2.4.9" stroke="#0b2914" stroke-width="1.2" stroke-linecap="round"/><path d="M2.5 16.4h19.5v1.2c0 .5-.4.9-.9.9H3.4c-.5 0-.9-.4-.9-.9z" fill="#b9f28c"/><path d="M5 18.6v1.6M9.5 18.6v1.6M17.5 18.6v1.6" stroke="#b9f28c" stroke-width="1.8" stroke-linecap="round"/></svg>';

  // Craque da temporada (mais gols + assistências): usa a foto de corpo inteiro (fotos-corpo.json) quando existir.
  function scorerCard(M, art, jogos) {
    if (!art) return '<div class="card"><h3>Craque da temporada</h3><p class="mudo">Aparece quando houver gols registrados.</p></div>';
    const corpo = M.fotosCorpoMap.get(norm(art.nome));
    const ga = art.g + art.a;
    const media = jogos ? (ga / jogos).toLocaleString('pt-BR', { maximumFractionDigits: 2 }) : '0';
    return `<div class="card artilheiro">
      <span class="artilheiro-marca" aria-hidden="true">${ga}</span>
      <div class="artilheiro-texto">
        <small class="craque-selo">★ Craque da temporada</small>
        <h2>${esc(art.nome)}</h2>
        <span class="artilheiro-info">${[art.pos, art.nac].filter(Boolean).map(esc).join(' · ')}</span>
        <div class="craque-ga">
          <small>Participações em gols</small>
          <strong>${ga}</strong>
        </div>
        <div class="craque-split">
          <div title="Gols">${ICONE_BOLA}<strong>${art.g}</strong><small>gols</small></div>
          <div title="Assistências">${ICONE_CHUTEIRA}<strong>${art.a}</strong><small>assist.</small></div>
        </div>
        <div class="craque-media">
          <small>G+A por jogo</small>
          <strong>${media}</strong>
        </div>
        <a class="botao secundario" href="#jogadores">Todos os jogadores →</a>
      </div>
      <div class="artilheiro-foto">${corpo ? `<img src="${esc(corpo)}" alt="${esc(art.nome)}" onload="if (this.naturalHeight > this.naturalWidth * 1.4) this.classList.add('alta')" onerror="this.remove()">` : avatar(art, 'gigante')}</div>
    </div>`;
  }

  // ---------- agenda de lançamentos ----------
  const NO_AR_MS = 60 * 60 * 1000; // por 1 hora depois do horário mostra "no ar"

  // Próximo lançamento em ms (UTC). Se o próximo episódio já tem Data na planilha, vale ela;
  // senão, o próximo dia/hora da agenda semanal, no fuso do canal.
  function proximoLancamento(cfg, agora = Date.now()) {
    const marcado = MODEL && MODEL.aguardando
      .filter(e => e.estreia != null && e.estreia + NO_AR_MS > agora)
      .sort((a, b) => a.estreia - b.estreia)[0];
    if (marcado) return marcado.estreia;
    const dias = agendaDias(cfg);
    if (!dias.length) return null;
    const off = (cfg.utc ?? -3) * 3600000;
    const local = new Date(agora + off); // "relógio" do canal lido via getUTC*
    for (let add = 0; add <= 7; add++) {
      const base = Date.UTC(local.getUTCFullYear(), local.getUTCMonth(), local.getUTCDate() + add);
      const dia = dias.find(x => x.i === new Date(base).getUTCDay());
      if (!dia) continue;
      const [h, min] = dia.hora.split(':').map(Number);
      const alvo = base + ((h || 0) * 60 + (min || 0)) * 60000 - off;
      if (alvo + NO_AR_MS > agora) return alvo;
    }
    return null;
  }

  // "domingo às 15h e quarta às 18h" (ou "terça e sexta, às 18h" quando a hora é a mesma).
  function textoAgenda(cfg) {
    const dias = agendaDias(cfg);
    const juntar = l => l.length > 1 ? `${l.slice(0, -1).join(', ')} e ${l[l.length - 1]}` : l.join('');
    if (new Set(dias.map(d => d.hora)).size <= 1) return `toda ${juntar(dias.map(d => d.nome))}, às ${fmtHora(dias[0] ? dias[0].hora : '18:00')}`;
    return `todo ${juntar(dias.map(d => `${d.nome} às ${fmtHora(d.hora)}`))}`.replace(/^todo (segunda|terça|quarta|quinta|sexta)/, 'toda $1');
  }

  // Faixa fina abaixo do destaque: próximo episódio, dia/hora e contagem regressiva.
  function agendaBar(M) {
    const cfg = M.temporadaInfo.lancamentos;
    if (!cfg) return '';
    // Número do próximo: o episódio já agendado na planilha (ex.: EP 01 da temporada nova);
    // senão, o seguinte ao último lançado.
    const agendado = M.aguardando.filter(e => !isIntro(e)).sort((a, b) => (a.estreia ?? Infinity) - (b.estreia ?? Infinity) || ordemEp(a, b))[0];
    const publicados = M.episodes.filter(e => !isIntro(e) && ytId(e.link));
    const prox = agendado ? agendado.n : (publicados.length ? publicados[publicados.length - 1].n : 0) + 1;
    const alvo = proximoLancamento(cfg);
    const off = (cfg.utc ?? -3) * 3600000;
    const local = alvo != null ? new Date(alvo + off) : null;
    const quando = local ? `${DIAS[local.getUTCDay()]}, ${fmtHora(`${pad2(local.getUTCHours())}:${pad2(local.getUTCMinutes())}`)}` : '';
    return `<div class="faixa-agenda">
      <span class="ponto-vivo"></span>
      <span class="agenda-proximo">Próximo episódio · <b>EP ${pad2(prox)}</b>${quando ? ` · ${esc(quando)}` : ''}</span>
      <span class="contagem" data-contagem aria-live="off"><span class="contagem-rotulo">faltam</span>
        <span><b data-u="d">–</b><small>d</small></span><span><b data-u="h">–</b><small>h</small></span><span><b data-u="m">–</b><small>min</small></span><span><b data-u="s">–</b><small>s</small></span>
      </span>
      <span class="agenda-regra">Novos episódios ${esc(textoAgenda(cfg))}</span>
    </div>`;
  }

  let contagemTimer = null;
  function startCountdown() {
    clearInterval(contagemTimer);
    const box = $app.querySelector('[data-contagem]');
    const cfg = MODEL && MODEL.temporadaInfo.lancamentos;
    if (!box || !cfg) return;
    const tick = () => {
      if (!box.isConnected) return clearInterval(contagemTimer);
      const alvo = proximoLancamento(cfg), agora = Date.now();
      if (alvo == null) return;
      // Quem está com o site aberto na hora da estreia vê o episódio liberar sem recarregar.
      if (ULTIMA_LEITURA && MODEL.aguardando.some(e => e.estreia != null && e.estreia <= agora)) {
        MODEL = build(...ULTIMA_LEITURA);
        applyBranding(MODEL);
        return render();
      }
      if (alvo <= agora) { box.classList.add('no-ar'); box.innerHTML = '<span class="contagem-rotulo">no ar agora!</span>'; return; }
      let s = Math.floor((alvo - agora) / 1000);
      const v = { d: Math.floor(s / 86400), h: Math.floor(s % 86400 / 3600), m: Math.floor(s % 3600 / 60), s: s % 60 };
      box.querySelectorAll('[data-u]').forEach(el => { el.textContent = el.dataset.u === 'd' ? v.d : pad2(v[el.dataset.u]); });
    };
    tick();
    contagemTimer = setInterval(tick, 1000);
  }

  // Tabela do Início: mostra até o 6º colocado e o resto aparece rolando dentro do card.
  function ajustarTabela() {
    $app.querySelectorAll('.fc-scroll[data-ate]').forEach(box => {
      const ultima = box.querySelector(`tr[data-pos="${box.dataset.ate}"]`);
      const card = box.closest('.tabela-fc');
      if (!ultima || !ultima.nextElementSibling) return card.classList.remove('rolavel');
      box.style.maxHeight = `${ultima.offsetTop + ultima.offsetHeight}px`;
      card.classList.add('rolavel');
      const fim = () => card.classList.toggle('no-fim', box.scrollTop + box.clientHeight >= box.scrollHeight - 4);
      box.addEventListener('scroll', fim, { passive: true });
      fim();
    });
  }

  // Fotos do treinador alternando a cada 10 segundos (o timer é refeito a cada render).
  let slideTimer = null;
  function startSlides() {
    clearInterval(slideTimer);
    const slides = [...$app.querySelectorAll('.treinador-foto img')];
    if (slides.length < 2 || matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    let i = 0;
    slideTimer = setInterval(() => {
      const vivos = slides.filter(s => s.isConnected);
      if (vivos.length < 2) return clearInterval(slideTimer);
      vivos[i % vivos.length].classList.remove('ativo');
      i++;
      vivos[i % vivos.length].classList.add('ativo');
    }, 10000);
  }

  function coachSection(M) {
    const t = M.treinador;
    if (!t || !t.nome) return '';
    const imagens = Array.isArray(t.imagens) ? t.imagens : t.imagem ? [{ src: t.imagem }] : [];
    const imgs = imagens.map((im, i) => `<img class="${i === 0 ? 'ativo' : ''}" src="${esc(im.src)}" alt="${esc(t.nome)}" style="object-position:${esc(im.posicao || 'center')}" onerror="this.remove()">`).join('');
    const marcos = (t.marcos || []).map(m => {
      const titulo = m.titulo || m.texto, sub = m.titulo ? m.texto : '';
      return `<li class="lt-item lt-${esc(m.tipo || 'clube')}${m.destaque ? ' lt-destaque' : ''}">
        <span class="lt-ano">${esc(m.ano)}</span>
        <span class="lt-ponto" aria-hidden="true">${LT_ICONES[m.tipo] || LT_ICONES.clube}</span>
        <b>${esc(titulo)}</b>${sub ? `<small>${esc(sub)}</small>` : ''}
      </li>`;
    }).join('');
    return `<section class="secao treinador-bloco">
      <span class="treinador-marca" aria-hidden="true">10</span>
      <div class="treinador">
        <div class="treinador-foto"><span>${esc(initials(t.nome))}</span>${imgs}</div>
        <div class="treinador-texto">
          <small class="sobretitulo">${esc(t.cargo || 'O treinador')}</small>
          <h2>${esc(t.nome)}</h2>
          ${(t.paragrafos || []).map((p, i) => `<p class="${i === 0 ? 'treinador-lead' : ''}">${esc(p)}</p>`).join('')}
        </div>
      </div>
      ${marcos ? `<div class="lt-bloco"><small class="sobretitulo">Trajetória</small><ol class="lt">${marcos}</ol></div>` : ''}
    </section>`;
  }

  // Ícones da linha do tempo do treinador (24x24, cor herdada).
  const LT_ICONES = {
    clube: '<svg viewBox="0 0 24 24" fill="currentColor"><path d="M12 2l8 3v6c0 5-3.5 9-8 11-4.5-2-8-6-8-11V5z"/></svg>',
    selecao: '<svg viewBox="0 0 24 24" fill="currentColor"><path d="M12 2l3 6.5 7 .8-5.2 4.8 1.5 7-6.3-3.6-6.3 3.6 1.5-7L2 9.3l7-.8z"/></svg>',
    titulo: '<svg viewBox="0 0 24 24" fill="currentColor"><path d="M7 3h10v2h3v3a4 4 0 0 1-4 4h-.3A5 5 0 0 1 13 14.9V18h3v3H8v-3h3v-3.1A5 5 0 0 1 8.3 12H8a4 4 0 0 1-4-4V5h3V3zm0 4H6v1a2 2 0 0 0 1 1.7V7zm10 0v2.7A2 2 0 0 0 18 8V7h-1z"/></svg>',
    treinador: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V2.5h6V4M8.5 10h7M8.5 14h4"/></svg>'
  };

  function recordCard(M, rec, car) {
    const c = car[rec.chave];
    if (!c) return '';
    const st = recordStatus(rec.valor, c.valor);
    const real = [rec.detentor, rec.quando].filter(Boolean).join(' · ');
    const atual = c.atual != null && rec.chave !== 'titulos' ? `<span class="mudo">Sequência atual: ${c.atual}</span>` : '';
    return `<article class="card recorde ${st.quebrado ? 'quebrado' : ''}">
      <header><h3>${esc(rec.titulo)}</h3>${st.quebrado ? '<span class="tag ok">quebrado</span>' : rec.confirmado ? '' : '<span class="tag" title="Valor ainda não conferido">a confirmar</span>'}</header>
      <div class="rec-numeros">
        <div><small>Recorde do clube</small><strong>${rec.valor ?? '—'}</strong><span>${esc(real || rec.obs)}</span></div>
        <div><small>Na carreira</small><strong>${c.valor}</strong><span>${esc(c.label || '—')}</span></div>
      </div>
      <div class="barra" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${st.pct}"><span style="width:${st.pct}%"></span></div>
      <p class="rec-status">${esc(st.texto)}</p>${atual}
    </article>`;
  }

  // ---------- páginas ----------
  function pageInicio(M) {
    const season = M.games.filter(g => g.temporada === M.temporadaAtual);
    const lastTableEp = ultimaTabela(M, M.temporadaAtual);
    const me = lastTableEp ? clubRow(M, lastTableEp.k) : null;
    const tab = M.campanhaFonte === 'tabela' ? me : null; // coluna campanha_fonte da aba Clube
    // Campanha e gols da temporada seguem a classificação do jogo (inclui partidas não gravadas);
    // sem tabela, usa os jogos registrados. Artilharia e assistências vêm sempre da aba Gols.
    const v = tab ? tab.v : season.filter(g => g.res === 'V').length;
    const e = tab ? tab.e : season.filter(g => g.res === 'E').length;
    const d = tab ? tab.d : season.filter(g => g.res === 'D').length;
    const gp = tab ? tab.gp : season.reduce((s, g) => s + g.gp, 0), gc = tab ? tab.gc : season.reduce((s, g) => s + g.gc, 0);
    const jogosTemp = tab ? tab.j : season.length;
    const st = playerStats(M, season);
    const gar = topBy(st, 'a');
    // Craque da temporada: mais participações em gols (gols + assistências); empate vai para quem fez mais gols.
    let craque = null;
    st.forEach(p => { const ga = p.g + p.a; if (ga > 0 && (!craque || ga > craque.g + craque.a || (ga === craque.g + craque.a && p.g > craque.g))) craque = p; });
    const forma = season.slice(-5).map(g => `<span class="res res-${g.res}" title="${esc(scoreline(M, g))}">${g.res}</span>`).join('');
    const last = M.episodes[M.episodes.length - 1];

    const car = careerRecords(M);
    const destaques = M.recordes
      .filter(r => r.valor != null && car[r.chave])
      .map(r => ({ r, pct: recordStatus(r.valor, car[r.chave].valor).pct }))
      .sort((a, b) => b.pct - a.pct)
      .slice(0, 3);

    const link = M.cfg.linkcanal ? `<a class="botao" href="${esc(M.cfg.linkcanal)}" target="_blank" rel="noopener">▶ Assistir no YouTube</a>` : '';
    // Destaque é a temporada (ex.: "Entre o Tango e os Lobos"); "Histórias em Campo" é a série.
    const temp = M.temporadaInfo;
    const serie = String(M.cfg.nomeportal || 'Histórias em Campo');
    const titulo = temp.logo
      ? `<img src="${esc(temp.logo)}" alt="${esc(temp.nome || serie)}" onerror="this.parentNode.textContent=this.alt">`
      : esc(temp.nome || serie);
    return `
      <section class="hero hero-temporada">
        <div class="hero-conteudo">
          <small class="hero-sobre">${esc(serie)} · Modo Carreira Realista</small>
          <h1 class="hero-logo">${titulo}</h1>
          ${temp.chamada ? `<p class="hero-chamada">${esc(temp.chamada)}</p>` : ''}
          <div class="botoes">${link}<a class="botao secundario" href="#episodios">Ver episódios</a></div>
        </div>
        <div class="hero-arte" aria-hidden="true">${temp.imagem ? `<img src="${esc(temp.imagem)}" alt="" onerror="this.remove()">` : ''}</div>
      </section>
      ${agendaBar(M)}

      <section class="secao grid grid-4">
        <div class="card stat stat-tile"><small>Posição atual</small><strong>${me ? ordinal(me.pos) : '—'}</strong><span>${me ? `${me.pts} pts · ${esc(M.liga)}` : 'sem tabela'}</span></div>
        <div class="card stat stat-tile"><small>Campanha na temporada</small><strong>${v}V ${e}E ${d}D</strong><div class="forma" aria-label="Últimos jogos">${forma}</div></div>
        <div class="card stat stat-tile"><small>Gols marcados / sofridos</small><strong>${gp} / ${gc}</strong><span>${plural(jogosTemp, 'jogo', 'jogos')}${tab ? ` · ${esc(M.liga)}` : ''}</span></div>
        <div class="card stat stat-tile"><small>Garçom da temporada</small><strong>${gar ? gar.a : 0}</strong><span>${gar ? `${esc(gar.nome)} · assistências` : '—'}</span></div>
      </section>

      <section class="secao grid grid-2">
        ${tableCard(M)}
        ${scorerCard(M, craque, season.length)}
      </section>

      ${last ? `<section class="secao"><div class="secao-topo"><h2>Último episódio</h2><a href="#episodios">Todos os episódios →</a></div><div class="ep-destaque">${episodeCard(M, last)}</div></section>` : ''}

      ${trofeusInicio(M)}

      ${coachSection(M)}

      <section class="secao card"><div class="secao-topo"><h3>Recordes na mira</h3><a href="#recordes">Todos →</a></div>
        <ul class="lista-simples">${destaques.map(({ r }) => {
          const c = car[r.chave], s = recordStatus(r.valor, c.valor);
          return `<li><div><b>${esc(r.titulo)}</b><small>${c.valor} de ${r.valor} · ${esc(s.texto)}</small><div class="barra" style="margin-top:6px"><span style="width:${s.pct}%"></span></div></div></li>`;
        }).join('') || '<li class="mudo">Cadastre os recordes na aba Recordes.</li>'}</ul>
      </section>`;
  }

  // Do mais novo para o mais antigo; em "Todas", com um título a cada temporada.
  function pageEpisodios(M) {
    const t = temporadaEscolhida(M);
    const eps = M.episodes.filter(e => t === 'todas' || e.temporada === t).reverse();
    let html = '', tempAtual;
    eps.forEach(e => {
      if (t === 'todas' && M.seasons.length > 1 && e.temporada !== tempAtual) {
        tempAtual = e.temporada;
        html += `<h3 class="grupo-temporada">Temporada ${esc(e.temporada)}</h3>`;
      }
      html += episodeCard(M, e);
    });
    return `<div class="secao-topo"><div><h2>Episódios</h2><span class="mudo">${plural(eps.filter(e => !isIntro(e)).length, 'episódio', 'episódios')}${t !== 'todas' && M.seasons.length > 1 ? ` · temporada ${esc(t)}` : ''}</span></div>
        ${seasonSelect(M)}</div>
      ${html || '<p class="estado">Nenhum episódio lançado nesta temporada ainda.</p>'}`;
  }

  // Do último jogo para o primeiro, agrupados por episódio.
  function pageJogos(M) {
    const t = temporadaEscolhida(M);
    const lista = M.games.filter(g => t === 'todas' || g.temporada === t);
    const topo = extra => `<div class="secao-topo"><div><h2>Jogos</h2>${extra}</div>${seasonSelect(M)}</div>`;
    if (!lista.length) return `${topo('')}<p class="estado">Nenhum jogo registrado nesta temporada ainda.</p>`;
    const games = [...lista].reverse();
    const v = lista.filter(g => g.res === 'V').length, e = lista.filter(g => g.res === 'E').length, d = lista.filter(g => g.res === 'D').length;
    const multi = t === 'todas' && M.seasons.length > 1;
    let html = '', epAtual;
    games.forEach(g => {
      if (g.k !== epAtual) {
        epAtual = g.k;
        const ep = M.episodes.find(x => x.k === g.k);
        html += `<h3 class="grupo-ep"><span>EP ${pad2(g.ep)}${multi ? ` · ${esc(g.temporada)}` : ''}</span>${ep && ep.titulo ? esc(ep.titulo) : ''}</h3>`;
      }
      html += matchCard(M, g);
    });
    return `${topo(`<span class="mudo">${plural(lista.length, 'jogo', 'jogos')} · ${v}V ${e}E ${d}D</span>`)}
      <p class="aviso-spoiler">Esta página mostra todos os resultados até o último episódio lançado.</p>
      <div class="lista-partidas">${html}</div>`;
  }

  function playerTags(p) {
    const tags = [];
    if (p.origem === 'base') tags.push(`<span class="tag base"${p.chegada != null ? ` title="Subiu no EP ${p.chegada}"` : ''}>Base</span>`);
    if (p.origem === 'reforco') tags.push(`<span class="tag"${p.chegada != null ? ` title="Chegou no EP ${p.chegada}"` : ''}>Reforço</span>`);
    if (p.situacao === 'emprestado') tags.push(`<span class="tag emprestado"${p.saida != null ? ` title="Emprestado no EP ${p.saida}"` : ''}>Emprestado</span>`);
    if (p.saidaFutura && !p.situacao) tags.push(`<span class="tag de-saida"${p.destinoFuturo ? ` title="Vendido: vai para ${esc(p.destinoFuturo)}"` : ''}>Sai em ${esc(p.saidaFutura)}</span>`);
    if (p.situacao === 'saiu') tags.push(`<span class="tag">${esc(p.situacaoLabel)}${p.saida != null ? ` no EP ${p.saida}` : ''}</span>`);
    if (p.situacao === 'saiu-antes') tags.push(`<span class="tag"${p.saidaTemp ? ` title="Saiu em ${esc(p.saidaTemp)}"` : ''}>Saiu</span>`);
    return tags.length ? ` ${tags.join(' ')}` : '';
  }

  const POS_ORDEM = ['gol', 'ld', 'zag', 'le', 'ala', 'vol', 'mc', 'md', 'me', 'mei', 'pd', 'pe', 'sa', 'ata'];
  // Quem saiu do clube não aparece na lista (continua contando nas estatísticas e em Transferências).
  const MOSTRAR = { todos: ['Todos', () => true], atual: ['No clube', p => !p.situacao], emprestados: ['Emprestados', p => p.situacao === 'emprestado'] };
  const ui = {
    sort: 'g', dir: -1, temporada: null, mostrar: 'todos',
    transf: { chegadas: { k: 'ep', dir: -1 }, saidas: { k: 'ep', dir: -1 } }
  };
  const ordemPosicao = p => { const i = POS_ORDEM.indexOf(norm(p)); return i < 0 ? 99 : i; };
  // Ordena transferências por jogador, posição, clube, valor ou episódio; vazios sempre no fim.
  function ordenarTransf(lista, { k, dir }) {
    const val = t => k === 'jogador' ? t.jogador : k === 'clube' ? t.clube : k === 'pos' ? ordemPosicao(t.pos) : k === 'valor' ? t.valor
      : t.ep == null ? null : (parseInt(t.temporada, 10) || 0) * 1000 + t.ep; // episódio, dentro da ordem das temporadas
    return [...lista].sort((a, b) => {
      const va = val(a), vb = val(b);
      if ((va == null || va === '') !== (vb == null || vb === '')) return va == null || va === '' ? 1 : -1;
      const c = typeof va === 'string' ? va.localeCompare(vb, 'pt-BR') : va - vb;
      return dir * c || (b.ep ?? 0) - (a.ep ?? 0);
    });
  }
  // Seletor de temporada (um só para todas as abas): só aparece quando já houver mais de uma.
  function seasonSelect(M, aceitaTodas = true) {
    if (M.seasons.length < 2) return '';
    const valor = temporadaEscolhida(M, aceitaTodas);
    const opcoes = [...M.seasons].reverse().map(s => `<option value="${esc(s)}" ${s === valor ? 'selected' : ''}>${esc(s)}${s === M.temporadaAtual ? ' (atual)' : ''}</option>`).join('');
    return `<label class="seletor-temporada">Temporada <select id="sel-temp">${opcoes}${aceitaTodas ? `<option value="todas" ${valor === 'todas' ? 'selected' : ''}>Todas</option>` : ''}</select></label>`;
  }

  // Elenco de uma temporada passada: quem já tinha chegado e ainda não tinha saído (ou saiu nela).
  function noElencoEm(p, t) {
    if (p.chegadaTemp && p.chegadaTemp > t) return false;
    if (p.situacao === 'saiu' || p.situacao === 'emprestado') return !p.saidaTemp || p.saidaTemp >= t;
    return true;
  }

  function pageJogadores(M) {
    const t = temporadaEscolhida(M);
    const atual = t === M.temporadaAtual;
    const games = t === 'todas' ? M.games : M.games.filter(g => g.temporada === t);
    const st = playerStats(M, games);
    // Temporada atual: elenco de hoje. Temporada passada: quem estava no clube nela. Todas: todo mundo.
    M.elenco.forEach((e, k) => {
      if (st.has(k)) return;
      if (atual ? true : t === 'todas' ? e.doElenco : noElencoEm(e, t)) st.set(k, { ...e, g: 0, a: 0 });
    });
    // Fora da temporada atual, a situação de hoje (emprestado, vendido) não vale: só a chegada e
    // a saída que aconteceram naquela temporada aparecem como etiqueta.
    const naquela = p => {
      // "Reforço" só na temporada em que o jogador chegou.
      if (atual) return p.origem === 'reforco' && p.chegadaTemp && p.chegadaTemp !== t ? { ...p, origem: '' } : p;
      // Venda já combinada naquela temporada para uma seguinte: aparece como "Sai em 2027/28".
      const q = { ...p, saidaFutura: p.destinoFuturo && p.saidaTemp > t && t !== 'todas' ? p.saidaTemp : '' };
      if (t === 'todas') return { ...q, situacao: p.situacao === 'saiu' ? 'saiu-antes' : '', situacaoLabel: '' };
      if (p.origem === 'reforco' && p.chegadaTemp !== t) q.origem = '';
      if (p.saidaTemp === t && p.situacao) return q;
      return { ...q, situacao: '', situacaoLabel: '' };
    };
    const list = [...st.values()].map(p => ({ ...naquela(p), ga: p.g + p.a }));
    const key = ui.sort, dir = ui.dir;
    // Posição segue a ordem do campo (goleiro → ataque); vazios vão sempre para o fim.
    const ordemPos = p => { const i = POS_ORDEM.indexOf(norm(p)); return i < 0 ? 99 : i; };
    const compara = (a, b) => {
      if (key === 'pos') return dir * (ordemPos(a.pos) - ordemPos(b.pos));
      if (key === 'nome' || key === 'nac') {
        if (!a[key] !== !b[key]) return a[key] ? -1 : 1;
        return dir * String(a[key]).localeCompare(String(b[key]), 'pt-BR');
      }
      return dir * (a[key] - b[key]);
    };
    list.sort((a, b) => compara(a, b) || b.g - a.g || b.a - a.a || a.nome.localeCompare(b.nome, 'pt-BR'));
    const top = k => { const p = [...list].sort((a, b) => b[k] - a[k])[0]; return p && p[k] > 0 ? p : null; };
    const [tg, ta, tga] = [top('g'), top('a'), top('ga')];
    const base = list.filter(p => p.origem === 'base' && p.situacao !== 'saiu');
    const th = (k, label, cls = '') => `<th data-sort="${k}" class="${cls} ${ui.sort === k ? 'ordenado' : ''}">${label}${ui.sort === k ? (ui.dir < 0 ? ' ▾' : ' ▴') : ''}</th>`;
    return `<div class="secao-topo"><div><h2>Jogadores</h2>${M.seasons.length > 1 ? `<span class="mudo">${t === 'todas' ? 'todas as temporadas' : `temporada ${esc(t)}`}</span>` : ''}</div>
        <div class="filtros">${seasonSelect(M)}
        <label>Mostrar <select id="sel-mostrar">${Object.entries(MOSTRAR).map(([k, [label]]) => `<option value="${k}" ${k === ui.mostrar ? 'selected' : ''}>${label}</option>`).join('')}</select></label></div>
      </div>
      <div class="grid grid-4" style="margin-bottom:16px">
        ${destaque('Artilheiro', tg, 'g')}
        ${destaque('Garçom', ta, 'a')}
        ${destaque('Participações em gols', tga, 'ga')}
        ${base.length ? `<div class="card stat"><small>Crias da base</small><strong>${plural(base.length, 'jogador', 'jogadores')}</strong><span>${plural(base.reduce((s, p) => s + p.g, 0), 'gol', 'gols')} · ${plural(base.reduce((s, p) => s + p.a, 0), 'assistência', 'assistências')}</span></div>` : ''}
      </div>
      <div class="tabela-wrap"><table>
        <thead><tr>${th('nome', 'Jogador', 'esq')}${th('pos', 'Pos')}${th('nac', 'País', 'esq')}${th('g', 'Gols')}${th('a', 'Assist.')}${th('ga', 'G+A')}</tr></thead>
        <tbody>${list.filter(p => !atual || p.situacao !== 'saiu').filter((MOSTRAR[ui.mostrar] || MOSTRAR.todos)[1]).map(p => `<tr class="${p.situacao === 'saiu' ? 'fora' : ''}"><td class="esq"><span class="jogador">${avatar(p)}<span>${esc(p.nome)}${playerTags(p)}</span></span></td><td class="mudo">${esc(p.pos)}</td><td class="esq mudo">${esc(p.nac)}</td><td class="pts">${p.g}</td><td>${p.a}</td><td>${p.ga}</td></tr>`).join('')}</tbody>
      </table></div>
      ${atual ? nationalities(M) : ''}`;
  }

  function destaque(rotulo, p, key) {
    return `<div class="card stat destaque"><small>${rotulo}</small>
      <div class="destaque-linha">${p ? avatar(p, 'medio') : ''}<div><strong>${p ? p[key] : 0}</strong><span>${p ? esc(p.nome) : '—'}</span></div></div>
    </div>`;
  }

  // Elenco atual (aba Elenco, sem quem saiu) agrupado por nacionalidade.
  function nationalities(M) {
    const atuais = [...M.elenco.values()].filter(p => p.doElenco && !p.situacao);
    if (!atuais.length) return '';
    const cont = new Map();
    atuais.forEach(p => { const n = p.nac || 'Não informado'; cont.set(n, (cont.get(n) || 0) + 1); });
    const lista = [...cont.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'pt-BR'));
    const max = lista[0][1];
    return `<section class="secao card">
      <div class="secao-topo"><h3>Elenco por nacionalidade</h3><span class="mudo">${plural(atuais.length, 'jogador', 'jogadores')} · ${plural(lista.length, 'país', 'países')}</span></div>
      <ul class="nacionalidades">${lista.map(([n, c]) => `<li><span class="nac-nome">${esc(n)}</span><span class="nac-barra"><span style="width:${Math.round(c / max * 100)}%"></span></span><b>${c}</b></li>`).join('')}</ul>
    </section>`;
  }

  function pageTransferencias(M) {
    const temp = temporadaEscolhida(M);
    const multi = temp === 'todas' && M.seasons.length > 1;
    const lista = temp === 'todas' ? M.transfers : M.transfers.filter(t => t.temporada === temp);
    const epRotulo = t => t.ep != null ? `EP ${pad2(t.ep)}${multi ? ` · ${esc(t.temporada)}` : ''}` : (multi ? esc(t.temporada) : '');
    const chegadas = ordenarTransf(lista.filter(t => t.tipo === 'chegada'), ui.transf.chegadas);
    const saidas = ordenarTransf(lista.filter(t => t.tipo === 'saida'), ui.transf.saidas);
    const seta = (grupo, k) => ui.transf[grupo].k === k ? (ui.transf[grupo].dir < 0 ? ' ▾' : ' ▴') : '';
    const thT = (grupo, k, label, cls = '') => `<th data-tsort="${grupo}:${k}" class="${cls} ${ui.transf[grupo].k === k ? 'ordenado' : ''}">${label}${seta(grupo, k)}</th>`;
    const chip = (k, label) => `<button type="button" class="chip-ordem ${ui.transf.chegadas.k === k ? 'ativo' : ''}" data-tsort="chegadas:${k}">${label}${seta('chegadas', k)}</button>`;
    const soma = l => l.reduce((s, t) => s + (t.valor || 0), 0);
    const gasto = soma(chegadas), receita = soma(saidas), saldo = receita - gasto;
    const valor = t => t.valor != null ? fmtMoney(t.valor) : esc(t.valorTexto || '—');
    const obs = t => t.obs ? `<span class="tag${norm(t.obs).startsWith('empre') ? ' emprestado' : ''}">${esc(t.obs)}</span>` : '';
    // "Sem clube", "Livre", "Base"... não são clubes: só texto, sem escudo.
    const semClube = nome => ['semclube', 'livre', 'base', 'aposentado', 'aposentou', 'dispensado'].includes(norm(nome));
    const clubeLinha = nome => !nome ? '<span class="mudo">—</span>'
      : semClube(nome) ? `<span class="mudo">${esc(nome)}</span>`
      : `<span class="clube-linha">${crest(M, nome, 'mini')}${esc(nome)}</span>`;

    const cards = chegadas.map(t => `<article class="card chegada">
      <div class="chegada-topo">${avatar(t, 'grande')}<div><h3>${esc(t.jogador)}</h3>
        <span class="mudo">${[t.pos, t.idade != null ? `${t.idade} anos` : '', t.nac].filter(Boolean).map(esc).join(' · ')}</span></div></div>
      <div class="chegada-linha"><small>Veio do</small>${clubeLinha(t.clube)}</div>
      <div class="chegada-linha"><small>Valor pago</small><strong class="valor">${valor(t)}</strong>${obs(t)}</div>
      ${epRotulo(t) ? `<span class="ep-tag">${epRotulo(t)}</span>` : ''}
    </article>`).join('');

    const linhas = saidas.map(t => `<tr>
      <td class="esq"><span class="jogador">${avatar(t)}<span>${esc(t.jogador)} ${obs(t)}</span></span></td>
      <td class="mudo">${esc(t.pos)}</td>
      <td class="esq">${clubeLinha(t.clube)}</td>
      <td class="pts">${valor(t)}</td>
      <td class="mudo">${epRotulo(t)}</td></tr>`).join('');

    return `<div class="secao-topo"><div><h2>Transferências</h2>${M.seasons.length > 1 ? `<span class="mudo">${temp === 'todas' ? 'todas as temporadas' : `temporada ${esc(temp)}`}</span>` : ''}</div>${seasonSelect(M)}</div>
      <div class="grid grid-3" style="margin-bottom:8px">
        <div class="card stat"><small>Investido em chegadas</small><strong>${fmtMoney(gasto)}</strong><span>${plural(chegadas.length, 'chegada', 'chegadas')}</span></div>
        <div class="card stat"><small>Arrecadado com saídas</small><strong>${fmtMoney(receita)}</strong><span>${plural(saidas.length, 'saída', 'saídas')}</span></div>
        <div class="card stat"><small>Saldo</small><strong class="${saldo >= 0 ? 'positivo' : 'negativo'}">${saldo < 0 ? '−' : ''}${fmtMoney(Math.abs(saldo))}</strong><span>${saldo >= 0 ? 'lucro no mercado' : 'investimento líquido'}</span></div>
      </div>
      <section class="secao"><div class="secao-topo"><h3 class="subtitulo">Chegadas</h3>
        ${chegadas.length > 1 ? `<div class="ordenar" role="group" aria-label="Ordenar chegadas"><small>Ordenar:</small>${chip('ep', 'Episódio')}${chip('jogador', 'Jogador')}${chip('pos', 'Posição')}${chip('clube', 'Clube')}${chip('valor', 'Valor')}</div>` : ''}</div>
        ${cards ? `<div class="grid grid-3">${cards}</div>` : '<p class="mudo">Nenhuma chegada registrada nesta temporada.</p>'}
      </section>
      <section class="secao"><h3 class="subtitulo">Saídas</h3>
        ${linhas ? `<div class="tabela-wrap tabela-saidas"><table>
          <thead><tr>${thT('saidas', 'jogador', 'Jogador', 'esq')}${thT('saidas', 'pos', 'Pos')}${thT('saidas', 'clube', 'Destino', 'esq')}${thT('saidas', 'valor', 'Valor recebido')}${thT('saidas', 'ep', 'Ep.')}</tr></thead>
          <tbody>${linhas}</tbody></table></div>` : '<p class="mudo">Nenhuma saída registrada nesta temporada.</p>'}
      </section>`;
  }

  const statusCls = s => { const n = norm(s); return n.startsWith('conclu') ? 'concluida' : n.startsWith('falh') ? 'falhou' : 'andamento'; };
  const ALVO_IC = '<svg viewBox="0 0 24 24" width="44" height="44" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5" fill="currentColor"/></svg>';

  const SUL_AMERICA = ['argentina', 'bolivia', 'brasil', 'chile', 'colombia', 'equador', 'paraguai', 'peru', 'uruguai', 'venezuela'];
  // Contagens automáticas pela coluna Chave da aba Metas.
  function metaAtual(M, m) {
    // A contagem automática olha o elenco de hoje: só vale para meta da temporada atual.
    // "argentinos" conta só a Argentina; "sulamericanos", a América do Sul toda.
    // Se a descrição da meta fala em argentinos, a chave "sulamericanos" também conta só a Argentina.
    const soArgentinos = m.chave === 'argentinos' || (m.chave === 'sulamericanos' && /argentin/i.test(`${m.meta} ${m.obs}`));
    if (soArgentinos && (!m.temporada || m.temporada === M.temporadaAtual)) return [...M.elenco.values()].filter(p => p.doElenco && !p.situacao && norm(p.nac) === 'argentina').length;
    if (m.chave === 'sulamericanos' && (!m.temporada || m.temporada === M.temporadaAtual)) return [...M.elenco.values()].filter(p => p.doElenco && !p.situacao && SUL_AMERICA.includes(norm(p.nac))).length;
    return m.atual;
  }

  function metaCard(M, m) {
    const src = !m.imagem ? '' : /^(https?:)?\/\/|\//.test(m.imagem) ? m.imagem : `assets/metas/${m.imagem}`;
    const atual = metaAtual(M, m);
    const batida = m.alvo != null && atual != null && atual >= m.alvo;
    const status = batida && !m.regra ? 'Concluída' : m.status;
    const cls = m.regra ? 'regra' : statusCls(status);
    const pct = m.alvo ? Math.min(100, Math.round((atual || 0) / m.alvo * 100)) : null;
    // Observação com ";" ou quebra de linha vira lista (ex.: faixas da regra de transferências).
    const itens = m.obs.split(/\s*;\s*|\n/).map(s => s.trim()).filter(Boolean);
    const texto = itens.length > 1 ? `<ul class="meta-lista">${itens.map(i => `<li>${esc(i)}</li>`).join('')}</ul>` : itens.length ? `<p>${esc(itens[0])}</p>` : '';
    return `<article class="card meta meta-${cls}">
      <div class="meta-img">${ALVO_IC}${src ? `<img src="${esc(src)}" alt="" loading="lazy" onerror="this.remove()">` : ''}</div>
      <div class="meta-corpo">
        <span class="status ${cls}">${m.regra ? 'Regra da carreira' : esc(status)}</span>
        <h3>${esc(m.meta)}</h3>
        ${texto}
        ${pct != null ? `<div class="barra"><span style="width:${pct}%"></span></div><small class="mudo">${atual ?? 0} de ${m.alvo}${m.chave ? ' · contagem automática do elenco' : ''}</small>` : ''}
      </div>
    </article>`;
  }

  function pageMetas(M) {
    // Meta sem Temporada é da temporada atual (metas antigas ficam guardadas quando têm a Temporada
    // preenchida); regra sem Temporada vale para a carreira toda.
    const t = M.temporadaAtual; // Metas mostram sempre a temporada atual, sem seletor
    const todas = M.metas.filter(m => m.regra ? !m.temporada || m.temporada === t : (m.temporada || M.temporadaAtual) === t);
    const metas = todas.filter(m => !m.regra), regras = todas.filter(m => m.regra);
    const statusDe = m => { const a = metaAtual(M, m); return m.alvo != null && a != null && a >= m.alvo ? 'concluida' : statusCls(m.status); };
    const conta = c => metas.filter(m => statusDe(m) === c).length;
    const nome = M.temporadaInfo.nome ? `${esc(M.temporadaInfo.nome)} · ` : '';
    return `<div class="secao-topo"><div><h2>Metas da temporada</h2><span class="mudo">${nome}${esc(t)}</span></div>
        <div class="filtros"><span class="mudo">${conta('concluida')} concluídas · ${conta('andamento')} em andamento · ${conta('falhou')} não alcançadas</span></div></div>
      ${metas.length ? `<div class="grid grid-3">${metas.map(m => metaCard(M, m)).join('')}</div>` : `<p class="estado">${t === M.temporadaAtual ? 'Cadastre as metas desta temporada na aba Metas da planilha (coluna Temporada).' : 'Nenhuma meta registrada nesta temporada.'}</p>`}
      ${regras.length ? `<section class="secao"><div class="secao-topo"><h2>Regras da carreira</h2><span class="mudo">O que vale em toda a série</span></div>
        <div class="grid grid-3">${regras.map(m => metaCard(M, m)).join('')}</div></section>` : ''}`;
  }

  // Troféu de cada título: assets/trofeus/<nome-do-campeonato>.png (ex.: "2. Bundesliga" -> 2-bundesliga.png).
  // Sem arquivo, fica uma taça desenhada.
  const slug = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  const TACA_SVG = '<svg class="vitrine-taca" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M7 3h10v2h3v3a4 4 0 0 1-4 4h-.3A5 5 0 0 1 13 14.9V18h3v3H8v-3h3v-3.1A5 5 0 0 1 8.3 12H8a4 4 0 0 1-4-4V5h3V3zm0 4H6v1a2 2 0 0 0 1 1.7V7zm10 0v2.7A2 2 0 0 0 18 8V7h-1z"/></svg>';
  // Vitrine: troféu sob um foco de luz, num pedestal, com a placa do título embaixo.
  function vitrine(t) {
    // Se a imagem não existir, a classe "falhou" a esconde e mostra a taça desenhada logo depois dela.
    const img = `<img src="assets/trofeus/${slug(t.comp)}.png" alt="Troféu: ${esc(t.comp)}" loading="lazy" onerror="this.classList.add('falhou')">${TACA_SVG}`;
    return `<figure class="vitrine">
      <div class="vitrine-palco"><span class="vitrine-foco" aria-hidden="true"></span>${img}<span class="vitrine-pedestal" aria-hidden="true"></span></div>
      <figcaption class="vitrine-placa"><small>Campeão · ${esc(t.temporada)}</small><b>${esc(t.comp)}</b>${t.obs ? `<p>${esc(t.obs)}</p>` : ''}</figcaption>
    </figure>`;
  }
  // Faixa do Início: os títulos da carreira, do mais recente para o mais antigo.
  function trofeusInicio(M) {
    if (!M.titulos.length) return '';
    const lista = [...M.titulos].sort((a, b) => String(b.temporada).localeCompare(String(a.temporada)));
    return `<section class="secao sala-trofeus">
      <div class="secao-topo"><div><small class="sobretitulo">Sala de troféus</small><h2>${lista.length === 1 ? 'Título conquistado' : `${lista.length} títulos conquistados`}</h2></div><a href="#recordes">Recordes e história →</a></div>
      <div class="vitrines">${lista.map(vitrine).join('')}</div>
    </section>`;
  }

  function pageRecordes(M) {
    const car = careerRecords(M);
    const reais = M.recordes.find(r => r.chave === 'titulos');
    const trofeuIc = '<span class="trofeu-ic" aria-hidden="true"><svg width="20" height="20" viewBox="0 0 24 24" fill="currentColor"><path d="M7 3h10v2h3v3a4 4 0 0 1-4 4h-.3A5 5 0 0 1 13 14.9V18h3v3H8v-3h3v-3.1A5 5 0 0 1 8.3 12H8a4 4 0 0 1-4-4V5h3V3zm0 4H6v1a2 2 0 0 0 1 1.7V7zm10 0v2.7A2 2 0 0 0 18 8V7h-1z"/></svg></span>';
    return `<div class="pagina-historia">
      <header class="historia-topo">
        <small>Arquivo do clube · desde 1945</small>
        <h2>Recordes históricos</h2>
        <p>Os marcos reais do VfL Wolfsburg até o início da série, frente ao que a carreira já escreveu.</p>
      </header>
      <div class="grid grid-3">${M.recordes.map(r => recordCard(M, r, car)).join('')}</div>

      <section class="secao">
        <div class="card"><h3>Sala de troféus</h3>
          <p class="mudo" style="margin:6px 0 4px">Na carreira</p>
          ${M.titulos.length ? `<div class="vitrines">${[...M.titulos].sort((a, b) => String(b.temporada).localeCompare(String(a.temporada))).map(vitrine).join('')}</div>` : '<ul class="lista-simples"><li class="mudo">Nenhum título ainda. A história está sendo escrita.</li></ul>'}
          ${reais && reais.obs ? `<p class="mudo" style="margin:14px 0 4px">História real do clube</p><ul class="lista-simples">${reais.obs.split(/·|;|\n/).map(s => s.trim()).filter(Boolean).map(s => `<li><div class="trofeu">${trofeuIc}<b>${esc(s)}</b></div></li>`).join('')}</ul>` : ''}
        </div>
      </section>
    </div>`;
  }

  // ---------- roteador ----------
  let MODEL = null;
  let ULTIMA_LEITURA = null; // planilha e arquivos já lidos, para refazer o modelo na hora de uma estreia
  const pages = { inicio: pageInicio, episodios: pageEpisodios, metas: pageMetas, jogos: pageJogos, jogadores: pageJogadores, transferencias: pageTransferencias, recordes: pageRecordes };
  let lastPage = null;

  function render() {
    const [p, arg] = location.hash.replace(/^#/, '').split('/');
    const page = pages[p] ? p : 'inicio';
    document.querySelectorAll('#nav a').forEach(a => a.classList.toggle('ativo', a.dataset.page === page));
    $app.innerHTML = pages[page](MODEL, arg);
    startSlides();
    startCountdown();
    ajustarTabela();
    if (page !== lastPage) window.scrollTo(0, 0);
    lastPage = page;
  }

  $app.addEventListener('change', ev => {
    if (ev.target.id === 'sel-temp') { ui.temporada = ev.target.value; render(); }
    if (ev.target.id === 'sel-mostrar') { ui.mostrar = ev.target.value; render(); }
  });
  $app.addEventListener('click', ev => {
    const ts = ev.target.closest('[data-tsort]');
    if (ts) {
      const [grupo, k] = ts.dataset.tsort.split(':'), o = ui.transf[grupo];
      // Texto e posição começam em ordem crescente; valor e episódio começam do maior.
      if (o.k === k) o.dir *= -1; else { o.k = k; o.dir = ['jogador', 'pos', 'clube'].includes(k) ? 1 : -1; }
      return render();
    }
    const th = ev.target.closest('th[data-sort]');
    if (!th) return;
    const k = th.dataset.sort;
    // Texto e posição começam em ordem crescente; números começam do maior.
    if (ui.sort === k) ui.dir *= -1; else { ui.sort = k; ui.dir = ['nome', 'pos', 'nac'].includes(k) ? 1 : -1; }
    render();
  });

  function applyBranding(M) {
    const hex = v => /^#[0-9a-f]{6}$/i.test(String(v || '').trim()) ? String(v).trim() : null;
    const root = document.documentElement.style;
    if (hex(M.cfg.corprimaria)) root.setProperty('--primary', hex(M.cfg.corprimaria));
    if (hex(M.cfg.corsecundaria)) root.setProperty('--secondary', hex(M.cfg.corsecundaria));
    const nome = String(M.cfg.nomeportal || 'Histórias em Campo');
    document.title = nome;
    document.getElementById('nome-portal').textContent = nome;
    document.getElementById('rodape-portal').textContent = nome;
    document.getElementById('sub-portal').textContent = [M.serie.jogo, M.serie.nome || M.clube].filter(Boolean).join(' · ') || `${M.clube} · Modo Carreira Realista`;
    // Seletor de série: só aparece quando houver mais de uma cadastrada.
    const $seletor = document.getElementById('seletor-serie');
    if ($seletor && M.series.length > 1) {
      $seletor.innerHTML = `<label><span class="sr-only">Série</span><select id="sel-serie" aria-label="Escolher série">${M.series.map(s =>
        `<option value="${esc(s.id)}" ${s.id === M.serie.id ? 'selected' : ''}>${esc([s.jogo, s.nome].filter(Boolean).join(' · '))}${s.atual ? ' (atual)' : ''}</option>`).join('')}</select></label>`;
      $seletor.hidden = false;
      document.getElementById('sel-serie').addEventListener('change', ev => {
        const atual = M.series.find(s => s.atual);
        // Troca só a série, mantendo outros parâmetros do link (como ?conferir).
        const params = new URLSearchParams(location.search);
        if (ev.target.value === (atual && atual.id)) params.delete('serie'); else params.set('serie', ev.target.value);
        const q = params.toString().replace(/=(?=&|$)/g, '');
        location.search = q ? `?${q}` : '';
      });
    }
    if (M.cfg.canal) document.getElementById('rodape-canal').textContent = M.cfg.canal;
    if (M.cfg.linkcanal) document.getElementById('rodape-canal').href = document.getElementById('link-youtube').href = M.cfg.linkcanal;
    // Escudo do topo: o da aba Clube; senão o encontrado pela automação; senão a inicial.
    const escudo = document.getElementById('escudo');
    const src = String(M.cfg.escudo || '') || clubInfo(M, M.clube).escudo;
    escudo.textContent = (M.clube.split(/\s+/).pop() || 'C')[0].toUpperCase();
    if (src) escudo.insertAdjacentHTML('beforeend', `<img src="${esc(src)}" alt="Escudo do ${esc(M.clube)}" referrerpolicy="no-referrer" onerror="this.remove()">`);

    const avisos = [];
    if (sim(M.cfg.dadosexemplo)) avisos.push('<div class="aviso"><b>Dados de exemplo.</b> Jogadores, placares e tabelas são fictícios, só para mostrar o formato do portal.</div>');
    // A conferência da planilha é só para quem edita: aparece apenas no link com ?conferir.
    if (new URLSearchParams(location.search).has('conferir')) {
      avisos.push(M.warnings.length
        ? `<details class="aviso" open><summary>Conferência da planilha: ${plural(M.warnings.length, 'ponto', 'pontos')} para revisar</summary><ul>${M.warnings.map(w => `<li>${esc(w)}</li>`).join('')}</ul></details>`
        : '<div class="aviso aviso-ok"><b>Conferência da planilha:</b> tudo certo, nenhum ponto para revisar.</div>');
      // Episódios já na planilha mas escondidos até a estreia.
      M.aguardando.forEach(e => {
        const quando = e.estreia != null
          ? `libera em ${new Date(e.estreia).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' })}`
          : 'libera quando o vídeo estiver publicado no canal (ou preencha a Data com dia e hora na aba Episodios)';
        avisos.push(`<div class="aviso aviso-info"><b>EP ${pad2(e.n)}${e.temporada ? ` (${esc(e.temporada)})` : ''} aguardando estreia:</b> jogos, gols, tabela e transferências desse episódio estão escondidos do público; ${esc(quando)}.</div>`);
      });
    }
    $avisos.innerHTML = avisos.join('');
  }

  async function init() {
    try {
      if (typeof XLSX === 'undefined') throw new Error('A biblioteca de leitura de planilhas não carregou. Verifique a conexão.');
      const bust = `?v=${Date.now()}`;
      // Arquivos de apoio são opcionais: sem eles, o site usa só a planilha.
      const optional = url => fetch(url + bust, { cache: 'no-store' }).then(r => r.ok ? r.json() : null).catch(() => null);
      // Série escolhida pelo link (?serie=id); sem parâmetro, abre a série atual do cadastro.
      const cadastro = await optional(SERIES_URL);
      if (!cadastro || !Array.isArray(cadastro.series) || !cadastro.series.length) throw new Error(`Não foi possível ler ${SERIES_URL}.`);
      const pedida = new URLSearchParams(location.search).get('serie');
      const serie = cadastro.series.find(s => s.id === pedida) || cadastro.series.find(s => s.id === cadastro.atual) || cadastro.series[0];
      const dataUrl = serieUrl(serie.id, 'dados.xlsx');
      const extrasReq = Promise.all([serieUrl(serie.id, 'videos.json'), FOTOS_URL, CLUBES_URL, serieUrl(serie.id, 'treinador.json'), FOTOS_CORPO_URL].map(optional));
      const res = await fetch(dataUrl + bust, { cache: 'no-store' });
      if (!res.ok) throw new Error(`Não foi possível baixar ${dataUrl} (HTTP ${res.status}).`);
      const wb = XLSX.read(await res.arrayBuffer(), { type: 'array' });
      const [videos, fotos, clubesJson, treinador, fotosCorpo] = await extrasReq;
      ULTIMA_LEITURA = [wb, { videos, fotos, clubesJson, treinador, fotosCorpo, serie, series: cadastro.series.map(s => ({ ...s, atual: s.id === cadastro.atual })) }];
      MODEL = build(...ULTIMA_LEITURA);
      applyBranding(MODEL);
      window.addEventListener('hashchange', render);
      render();
    } catch (err) {
      console.error(err);
      $app.innerHTML = `<div class="estado erro"><b>Não foi possível carregar os dados.</b><br>${esc(err.message)}</div>`;
    }
  }

  init();
})();
