/**
 * Dia de Jogos — backend na Planilha Google (Apps Script)
 *
 * Como usar:
 * 1. Na planilha: Extensões > Apps Script, cole este arquivo inteiro em Code.gs.
 * 2. Rode a função `setup` uma vez (cria as abas e a configuração inicial).
 * 3. Implantar > Nova implantação > Tipo: App da Web
 *      Executar como: Eu  |  Quem pode acessar: Qualquer pessoa
 * 4. Copie a URL /exec e cole em API_URL no index.html.
 *
 * Toda a regra do campeonato (classificação, chave, horários livres) roda no site.
 * Aqui só lemos e gravamos as abas, com trava para escritas simultâneas.
 */

const ABAS = {
  Config: ['Chave', 'Valor'],
  Jogadores: ['Nome', 'Campeonato', 'Grupo'],
  Chave: ['Campeonato', 'Jogo', 'Lado A', 'Lado B'],
  Jogos: ['ID', 'Campeonato', 'Fase', 'Jogador A', 'Jogador B', 'Data', 'Hora', 'Games A', 'Games B', 'Obs', 'Atualizado'],
  Disponibilidade: ['Jogador', 'Horários', 'Atualizado'],
  Bloqueios: ['Data', 'Hora', 'Motivo'],
};

const RE_DATA = /^\d{4}-\d{2}-\d{2}$/;
const RE_HORA = /^\d{2}:\d{2}$/;

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(ABAS).forEach(function (nome) {
    let sh = ss.getSheetByName(nome);
    if (!sh) sh = ss.insertSheet(nome);
    if (sh.getLastRow() === 0) {
      sh.appendRow(ABAS[nome]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, ABAS[nome].length).setFontWeight('bold');
    }
  });
  // Colunas de texto puro, para o Sheets não transformar "2026-12-09" e "22:00" em data/hora
  ss.getSheetByName('Config').getRange('B:B').setNumberFormat('@');
  ss.getSheetByName('Jogos').getRange('F:G').setNumberFormat('@');
  ss.getSheetByName('Disponibilidade').getRange('B:B').setNumberFormat('@');
  ss.getSheetByName('Bloqueios').getRange('A:B').setNumberFormat('@');

  const tz = ss.getSpreadsheetTimeZone();
  const cfg = ss.getSheetByName('Config');
  if (cfg.getLastRow() === 1) {
    cfg.getRange(2, 1, 7, 2).setValues([
      ['NOME_EVENTO', '3º Dia de Jogos'],
      ['ADMIN_SENHA', 'troque-esta-senha'],
      ['INICIO', Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')],
      ['FIM', '2026-12-31'],
      ['HORARIOS_SEG_SEX', '12:00, 17:00, 22:00'],
      ['HORARIOS_SAB', '16:00, 17:00, 18:00, 19:00, 20:00'],
      ['HORARIOS_DOM', '10:00, 11:00, 12:00, 13:00, 14:00, 15:00, 16:00, 17:00'],
    ]);
  }
  // chaves que versões novas precisam (não mexe nas que já existem)
  const tem = ler('Config').map(function (l) { return l[0]; });
  if (tem.indexOf('CAMPEONATOS') < 0) cfg.appendRow(['CAMPEONATOS', 'Iniciante, Intermediário, Feminino']);
  const chave = ss.getSheetByName('Chave');
  if (chave.getLastRow() === 1) {
    const c = 'Intermediário';
    chave.getRange(2, 1, 7, 4).setValues([
      [c, 'QF1', '1E', 'M3'],
      [c, 'QF2', '1D', 'M2'],
      [c, 'QF3', 'M1', '1A'],
      [c, 'QF4', '1B', '1C'],
      [c, 'SF1', 'V:QF1', 'V:QF2'],
      [c, 'SF2', 'V:QF3', 'V:QF4'],
      [c, 'F', 'V:SF1', 'V:SF2'],
    ]);
  }
}

/* ---------- API ---------- */

function doGet() {
  return saida(tudo());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    acao(req);
    return saida(tudo());
  } catch (err) {
    return saida({ ok: false, erro: String((err && err.message) || err) });
  } finally {
    lock.releaseLock();
  }
}

function acao(r) {
  if (r.acao === 'disponibilidade') return salvarDisponibilidade(r);
  if (String(r.senha || '') !== senhaAdmin()) throw new Error('Senha do organizador incorreta.');
  switch (r.acao) {
    case 'ping': return;
    case 'marcar': return marcar(r);
    case 'marcarVarios': return (r.itens || []).forEach(function (x) { marcar(x); });
    case 'desmarcar': return upsert('Jogos', r.id, { 6: '', 7: '', 11: new Date() });
    case 'placar': return placar(r);
    case 'config': return salvarConfig(r);
    case 'jogadores': return salvarJogadores(r);
    case 'chave': return salvarChave(r);
    case 'bloqueios': return salvarBloqueios(r);
    default: throw new Error('Ação desconhecida: ' + r.acao);
  }
}

function salvarDisponibilidade(r) {
  const nome = String(r.nome || '').trim();
  const existe = ler('Jogadores').some(function (l) { return l[0] === nome; });
  if (!existe) throw new Error('Jogador não encontrado: ' + nome);
  const lista = (r.horarios || []).map(String).filter(function (h) {
    const p = h.split(' ');
    return p.length === 2 && RE_DATA.test(p[0]) && RE_HORA.test(p[1]);
  });
  upsert('Disponibilidade', nome, { 2: lista.sort().join(', '), 3: new Date() });
}

function marcar(r) {
  if (!RE_DATA.test(r.data) || !RE_HORA.test(r.hora)) throw new Error('Data ou hora inválida.');
  const ocupado = ler('Jogos').some(function (l) {
    return l[0] !== r.id && l[5] === r.data && l[6] === r.hora;
  });
  if (ocupado) throw new Error('Esse horário acabou de ser ocupado por outro jogo. Escolha outro.');
  upsert('Jogos', r.id, { 2: r.camp, 3: r.fase, 4: r.a, 5: r.b, 6: r.data, 7: r.hora, 11: new Date() });
}

function placar(r) {
  const ga = parseInt(r.ga, 10), gb = parseInt(r.gb, 10);
  if (isNaN(ga) || isNaN(gb) || ga < 0 || gb < 0) throw new Error('Placar inválido.');
  if (ga === gb) throw new Error('Placar empatado: registre com o game extra.');
  upsert('Jogos', r.id, { 2: r.camp, 3: r.fase, 4: r.a, 5: r.b, 8: ga, 9: gb, 10: r.obs || '', 11: new Date() });
}

/* ---------- edição pelo admin ---------- */

const CONFIG_EDITAVEL = ['NOME_EVENTO', 'INICIO', 'FIM', 'HORARIOS_SEG_SEX', 'HORARIOS_SAB', 'HORARIOS_DOM', 'CAMPEONATOS'];

function salvarConfig(r) {
  const v = r.valores || {};
  Object.keys(v).forEach(function (k) {
    if (CONFIG_EDITAVEL.indexOf(k) < 0) return;
    if ((k === 'INICIO' || k === 'FIM') && v[k] && !RE_DATA.test(v[k])) throw new Error('Data inválida em ' + k);
    upsert('Config', k, { 2: String(v[k]) });
  });
  if (r.novaSenha) upsert('Config', 'ADMIN_SENHA', { 2: String(r.novaSenha) });
}

/** Substitui os jogadores de um campeonato. r.lista = [[nome, grupo]], r.renomes = [[de, para]] */
function salvarJogadores(r) {
  const camp = String(r.camp || '').trim();
  if (!camp) throw new Error('Campeonato vazio.');
  const lista = (r.lista || []).map(function (l) { return [String(l[0] || '').trim(), String(l[1] || '').trim().toUpperCase()]; })
    .filter(function (l) { return l[0]; });
  const outros = ler('Jogadores').filter(function (l) { return l[1] !== camp; });
  const vistos = {};
  outros.concat(lista).forEach(function (l) {
    if (vistos[l[0]]) throw new Error('Nome repetido: ' + l[0] + '. Use nomes diferentes (ex.: com sobrenome).');
    vistos[l[0]] = 1;
  });
  lista.forEach(function (l) { if (!/^[A-Z]?$/.test(l[1])) throw new Error('Grupo inválido para ' + l[0] + ' (use uma letra).'); });
  (r.renomes || []).forEach(function (x) { if (x[0] && x[1] && x[0] !== x[1]) renomear(String(x[0]), String(x[1]).trim()); });
  substituir('Jogadores', outros.concat(lista.map(function (l) { return [l[0], camp, l[1]]; })));
}

function renomear(de, para) {
  // Jogos: o ID dos jogos de grupo leva os nomes em ordem; refaz o ID e troca os lados se a ordem mudar
  const sh = aba('Jogos'), n = sh.getLastRow();
  if (n > 1) {
    const rg = sh.getRange(2, 1, n - 1, ABAS.Jogos.length), vals = rg.getValues();
    vals.forEach(function (l) {
      const partes = String(l[0]).split('|');
      if (partes.length === 3 && partes[2].indexOf(' x ') > 0) {
        const nomes = partes[2].split(' x ').map(function (x) { return x === de ? para : x; });
        const ord = nomes.slice().sort();
        l[0] = partes[0] + '|' + partes[1] + '|' + ord.join(' x ');
        // placar está na ordem antiga (nomes[0] = Games A): acompanha a nova ordem
        if (ord[0] !== nomes[0]) { const t = l[7]; l[7] = l[8]; l[8] = t; }
        l[3] = ord[0]; l[4] = ord[1];
      } else {
        if (l[3] === de) l[3] = para;
        if (l[4] === de) l[4] = para;
      }
    });
    rg.setValues(vals);
  }
  ['Disponibilidade'].forEach(function (nome) {
    const s = aba(nome), m = s.getLastRow();
    if (m < 2) return;
    const r = s.getRange(2, 1, m - 1, 1), v = r.getValues();
    v.forEach(function (l) { if (l[0] === de) l[0] = para; });
    r.setValues(v);
  });
  const c = aba('Chave'), k = c.getLastRow();
  if (k > 1) {
    const r = c.getRange(2, 3, k - 1, 2), v = r.getValues();
    v.forEach(function (l) { if (l[0] === de) l[0] = para; if (l[1] === de) l[1] = para; });
    r.setValues(v);
  }
}

/** Substitui a chave de um campeonato. r.linhas = [[jogo, ladoA, ladoB]] */
function salvarChave(r) {
  const camp = String(r.camp || '').trim();
  if (!camp) throw new Error('Campeonato vazio.');
  const linhas = (r.linhas || []).map(function (l) { return [camp, String(l[0] || '').trim().toUpperCase(), String(l[1] || '').trim(), String(l[2] || '').trim()]; })
    .filter(function (l) { return l[1]; });
  const outros = ler('Chave').filter(function (l) { return l[0] !== camp; });
  substituir('Chave', outros.concat(linhas));
}

/** Substitui todos os bloqueios. r.linhas = [[data, hora, motivo]] */
function salvarBloqueios(r) {
  const linhas = (r.linhas || []).map(function (l) { return [String(l[0] || ''), String(l[1] || ''), String(l[2] || '')]; })
    .filter(function (l) { return RE_DATA.test(l[0]) && (!l[1] || RE_HORA.test(l[1])); });
  substituir('Bloqueios', linhas);
}

/** Reescreve todas as linhas (abaixo do cabeçalho) de uma aba. */
function substituir(nome, linhas) {
  const sh = aba(nome), w = ABAS[nome].length, n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, w).clearContent();
  if (!linhas.length) return;
  const rg = sh.getRange(2, 1, linhas.length, w);
  rg.setNumberFormat('@');
  rg.setValues(linhas.map(function (l) { const x = l.slice(0, w); while (x.length < w) x.push(''); return x; }));
}

/* ---------- planilha ---------- */

function tudo() {
  const config = {};
  ler('Config').forEach(function (l) {
    if (l[0] && l[0] !== 'ADMIN_SENHA') config[l[0]] = l[1];
  });
  return {
    ok: true,
    config: config,
    jogadores: ler('Jogadores'),
    chave: ler('Chave'),
    jogos: ler('Jogos'),
    disp: ler('Disponibilidade'),
    bloqueios: ler('Bloqueios'),
  };
}

function senhaAdmin() {
  const l = ler('Config').filter(function (x) { return x[0] === 'ADMIN_SENHA'; })[0];
  return l ? String(l[1]) : '';
}

function aba(nome) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh) throw new Error('Aba "' + nome + '" não existe. Rode setup().');
  return sh;
}

function ler(nome) {
  const sh = aba(nome);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, n - 1, ABAS[nome].length).getValues()
    .map(function (l) { return l.map(function (v) { return norm(v, tz); }); })
    .filter(function (l) { return l.some(function (v) { return v !== ''; }); });
}

function norm(v, tz) {
  if (v instanceof Date) {
    return v.getFullYear() < 1900
      ? Utilities.formatDate(v, tz, 'HH:mm')
      : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return v === null || v === undefined ? '' : String(v).trim();
}

/** Atualiza (ou cria) a linha cuja coluna A é `chave`. `valores` = {numeroDaColuna: valor} */
function upsert(nome, chave, valores) {
  if (!chave) throw new Error('ID vazio.');
  const sh = aba(nome);
  const n = sh.getLastRow();
  let linha = 0;
  if (n > 1) {
    const ids = sh.getRange(2, 1, n - 1, 1).getValues().map(function (l) { return String(l[0]); });
    const i = ids.indexOf(String(chave));
    if (i >= 0) linha = i + 2;
  }
  if (!linha) {
    linha = n + 1;
    sh.getRange(linha, 1).setValue(chave);
  }
  Object.keys(valores).forEach(function (c) {
    sh.getRange(linha, Number(c)).setValue(valores[c]);
  });
}

function saida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
