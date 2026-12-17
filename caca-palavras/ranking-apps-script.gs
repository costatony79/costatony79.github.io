/**
 * Ranking da turma do Caça-palavras.
 * Cole este código em Extensões > Apps Script da planilha e implante como "App da Web".
 * Cada partida concluída vira uma linha na aba "Ranking".
 */

const ABA = 'Ranking';
// Planilha "Ranking Caça-palavras" do professor Tony
const PLANILHA_ID = '1nZpHu40keyHrFbHJv2gwc88TZizfHGlG2Cj5PAPq8nw';
const TEMAS = {
  animais: 'Animais', alimentos: 'Alimentos e cozinha', corpo: 'Corpo humano e saúde',
  natureza: 'Natureza e espaço', geografia: 'Geografia', casa: 'Casa e escola',
  profissoes: 'Profissões e esportes', verbos: 'Verbos', mix: 'Surpresa'
};
const NIVEIS = { facil: 'Fácil', medio: 'Médio', dificil: 'Difícil' };
const TEMPO_MINIMO = 10;   // segundos: tempos menores são descartados
const TEMPO_MAXIMO = 7200; // 2 horas

// Funciona colado dentro de uma planilha (Extensões > Apps Script) ou como projeto
// avulso em script.google.com: nesse caso, cria a planilha "Ranking Caça-palavras" no seu Drive.
function planilha_() {
  const props = PropertiesService.getScriptProperties();
  const id = PLANILHA_ID || props.getProperty('PLANILHA');
  if (id) return SpreadsheetApp.openById(id);
  const p = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('Ranking Caça-palavras');
  props.setProperty('PLANILHA', p.getId());
  return p;
}

// Rode esta função uma vez pelo editor (botão Executar) para criar a planilha e ver o endereço dela.
function prepararPlanilha() {
  const p = planilha_();
  aba_();
  Logger.log('Planilha do ranking: ' + p.getUrl());
}

function aba_() {
  const planilha = planilha_();
  let aba = planilha.getSheetByName(ABA);
  if (!aba) {
    aba = planilha.insertSheet(ABA);
    aba.appendRow(['Data e hora', 'Nome', 'Tema', 'Nível', 'Tempo', 'Segundos', 'Código do tema', 'Código do nível', 'ID']);
    aba.setFrozenRows(1);
    aba.getRange('1:1').setFontWeight('bold');
    aba.hideColumns(7, 3);
  }
  return aba;
}

function mmss_(s) {
  return String(Math.floor(s / 60)).padStart(2, '0') + ':' + String(s % 60).padStart(2, '0');
}

function top10_(tema, nivel) {
  const aba = aba_();
  if (aba.getLastRow() < 2) return [];
  const linhas = aba.getRange(2, 1, aba.getLastRow() - 1, 9).getValues();
  return linhas
    .filter(l => l[6] === tema && l[7] === nivel && l[1] !== '' && Number(l[5]) > 0)
    .sort((a, b) => Number(a[5]) - Number(b[5]))
    .slice(0, 10)
    .map(l => ({ id: String(l[8]), n: String(l[1]).replace(/^'/, ''), s: Number(l[5]) }));
}

function resposta_(dados) {
  return ContentService.createTextOutput(JSON.stringify(dados)).setMimeType(ContentService.MimeType.JSON);
}

// Leitura do ranking: ...exec?tema=animais&nivel=facil
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!TEMAS[p.tema] || !NIVEIS[p.nivel]) return resposta_({ ok: false, erro: 'tema ou nível inválido' });
  return resposta_({ ok: true, top: top10_(p.tema, p.nivel) });
}

// Registro de uma partida concluída
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return resposta_({ ok: false, erro: 'dados inválidos' }); }
  const tema = String(d.tema || ''), nivel = String(d.nivel || '');
  const s = Math.round(Number(d.s));
  let nome = String(d.n || '').replace(/\s+/g, ' ').trim().slice(0, 30);
  const id = String(d.id || '').replace(/[^a-z0-9]/gi, '').slice(0, 20);
  if (!TEMAS[tema] || !NIVEIS[nivel] || !nome || !id || !(s >= TEMPO_MINIMO && s <= TEMPO_MAXIMO)) {
    return resposta_({ ok: false, erro: 'partida inválida' });
  }
  if (/^[=+\-@]/.test(nome)) nome = "'" + nome; // evita que o nome vire fórmula na planilha

  const trava = LockService.getScriptLock();
  trava.waitLock(10000);
  try {
    aba_().appendRow([new Date(), nome, TEMAS[tema], NIVEIS[nivel], mmss_(s), s, tema, nivel, id]);
  } finally {
    trava.releaseLock();
  }
  return resposta_({ ok: true, top: top10_(tema, nivel) });
}
