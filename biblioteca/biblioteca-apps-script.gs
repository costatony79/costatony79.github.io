/**
 * Biblioteca da turma: lista os PDFs da pasta "livros_pdf_site" do Drive
 * e entrega cada livro para o leitor do site.
 * Implante como "App da Web" (Executar como: Eu · Quem pode acessar: Qualquer pessoa).
 */

const PASTA_ID = '1ggb2-Jh2M0iqi6geUcF-PhMGyKktaDOd'; // pasta livros_pdf_site

function json_(dados) {
  return ContentService.createTextOutput(JSON.stringify(dados)).setMimeType(ContentService.MimeType.JSON);
}

// Só entrega arquivos PDF que estão dentro da pasta (ou de subpastas dela).
function livro_(id) {
  let f;
  try { f = DriveApp.getFileById(String(id || '')); } catch (e) { return null; }
  if (f.getMimeType() !== MimeType.PDF || f.isTrashed()) return null;
  const pais = [f.getParents()];
  const vistos = {};
  while (pais.length) {
    const it = pais.pop();
    while (it.hasNext()) {
      const p = it.next(), pid = p.getId();
      if (pid === PASTA_ID) return f;
      if (!vistos[pid]) { vistos[pid] = true; pais.push(p.getParents()); }
    }
  }
  return null;
}

function lista_() {
  const props = PropertiesService.getScriptProperties();
  const livros = [];
  const percorre = (pasta, colecao) => {
    const arquivos = pasta.getFilesByType(MimeType.PDF);
    while (arquivos.hasNext()) {
      const f = arquivos.next();
      const v = f.getLastUpdated().getTime();
      let m = null;
      try { m = JSON.parse(props.getProperty('m_' + f.getId()) || 'null'); } catch (e) {}
      const ok = m && m.v === v;
      livros.push({
        id: f.getId(),
        nome: f.getName().replace(/\.pdf$/i, ''),
        colecao: colecao,
        bytes: f.getSize(),
        v: v,
        paginas: ok ? m.p : null,
        palavras: ok ? m.w : null
      });
    }
    const subs = pasta.getFolders();
    while (subs.hasNext()) { const s = subs.next(); percorre(s, s.getName()); }
  };
  percorre(DriveApp.getFolderById(PASTA_ID), '');
  livros.sort((a, b) => a.nome.localeCompare(b.nome, 'pt-BR'));
  return livros;
}

// GET ...exec            -> lista de livros
// GET ...exec?pdf=ID     -> o PDF em base64
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.pdf) {
    const f = livro_(p.pdf);
    if (!f) return json_({ ok: false, erro: 'livro não encontrado' });
    return json_({ ok: true, id: f.getId(), v: f.getLastUpdated().getTime(), b64: Utilities.base64Encode(f.getBlob().getBytes()) });
  }
  return json_({ ok: true, livros: lista_() });
}

// POST {id, p, w}: guarda páginas e palavras calculadas pelo leitor,
// para a lista já mostrar esses números para os próximos visitantes.
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  const f = livro_(d.id);
  const pags = Math.round(Number(d.p)), pal = Math.round(Number(d.w));
  if (!f || !(pags >= 1 && pags <= 5000) || !(pal >= 0 && pal <= 5000000)) return json_({ ok: false });
  PropertiesService.getScriptProperties().setProperty('m_' + f.getId(), JSON.stringify({ v: f.getLastUpdated().getTime(), p: pags, w: pal }));
  return json_({ ok: true });
}

// Rode uma vez pelo editor para autorizar e ver quantos livros há na pasta.
function testar() {
  Logger.log(lista_().length + ' livro(s) na pasta');
}
