/**
 * ArtCode · Leads do site para Google Planilhas
 * Cole este código em Extensões → Apps Script da sua planilha.
 * Cada resposta do quiz vira uma linha, com pontuação, prioridade e mensagem sugerida.
 */

const ABA = 'Leads';
const COLUNAS = ['Recebido em', 'Prioridade', 'Pontos', 'Nome', 'WhatsApp', 'Instagram', 'Seguidores', 'No Google', 'Tipo de imóvel', 'Desafio', 'Mensagem sugerida', 'Status', 'Origem'];

const PONTOS = {
  seguidores: { 'ate-2mil': 0, '2-10mil': 1, '10-30mil': 2, '30mil+': 3 },
  google: { 'nada': 3, 'so-instagram': 3, 'linktree': 2, 'ja-tenho-site': 0 },
  tipo: { 'economico': 1, 'medio': 2, 'alto': 3, 'nao-informou': 1 },
  desafio: { 'confianca': 2, 'converter': 2, 'gerar-contatos': 1, 'nao-informou': 1 }
};

const NOMES = {
  seguidores: { 'ate-2mil': 'Até 2 mil', '2-10mil': '2 a 10 mil', '10-30mil': '10 a 30 mil', '30mil+': 'Mais de 30 mil' },
  google: { 'nada': 'Nada', 'so-instagram': 'Só Instagram', 'linktree': 'Linktree/Beacons', 'ja-tenho-site': 'Já tem site' },
  tipo: { 'economico': 'Econômico/MCMV', 'medio': 'Médio padrão', 'alto': 'Alto padrão', 'nao-informou': 'Não informou' },
  desafio: { 'gerar-contatos': 'Gerar contatos', 'converter': 'Converter contatos', 'confianca': 'Passar confiança', 'nao-informou': 'Não informou' }
};

function mensagem(d, nome) {
  d = d || {};
  const n = (nome || '').split(' ')[0] || 'tudo bem';
  const base = `Oi, ${n}! Aqui é o Yago, da ArtCode. Recebi suas respostas no nosso site. `;
  switch (d.desafio) {
    case 'confianca': return base + 'Você comentou que quer passar mais confiança. Já dei uma olhada no seu Instagram e tenho uma ideia de site com os seus próprios vídeos. Posso te mostrar em 15 minutos?';
    case 'converter': return base + 'Você comentou que quer transformar mais contatos em visitas. Tenho uma ideia de site com simulação que chega pronta no seu WhatsApp. Posso te mostrar em 15 minutos?';
    case 'gerar-contatos': return base + 'Você comentou que quer gerar mais contatos. Montei uma ideia de site e perfil no Google para quem te pesquisa te encontrar. Posso te mostrar em 15 minutos?';
    default: return base + 'Já dei uma olhada no seu Instagram e tenho uma ideia de site com os seus vídeos e imóveis. Posso te mostrar em 15 minutos?';
  }
}

function aba_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA);
  if (!sh) sh = ss.insertSheet(ABA);
  if (sh.getLastRow() === 0) {
    sh.appendRow(COLUNAS);
    sh.getRange(1, 1, 1, COLUNAS.length).setFontWeight('bold').setBackground('#000000').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const limpa = v => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, 200);
    const pts = ['seguidores', 'google', 'tipo', 'desafio'].reduce((s, k) => s + ((PONTOS[k] || {})[d[k]] || 0), 0);
    const prio = pts >= 8 ? 'ALTA' : pts >= 5 ? 'MÉDIA' : 'BAIXA';
    const sh = aba_();
    sh.appendRow([
      new Date(), prio, pts, limpa(d.nome), limpa(d.whatsapp), limpa(d.instagram),
      NOMES.seguidores[d.seguidores] || limpa(d.seguidores), NOMES.google[d.google] || limpa(d.google),
      NOMES.tipo[d.tipo] || limpa(d.tipo), NOMES.desafio[d.desafio] || limpa(d.desafio),
      mensagem(d, d.nome), 'Novo', limpa(d.origem)
    ]);
    const cor = prio === 'ALTA' ? '#FCE8EA' : prio === 'MÉDIA' ? '#FFF6E0' : '#F3F3F3';
    sh.getRange(sh.getLastRow(), 1, 1, COLUNAS.length).setBackground(cor);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/** Rode esta função uma vez para criar a aba e testar. */
function testar() {
  doPost({ postData: { contents: JSON.stringify({ nome: 'Teste ArtCode', whatsapp: '85999999999', instagram: '@teste', seguidores: '30mil+', google: 'so-instagram', tipo: 'medio', desafio: 'confianca', origem: 'teste' }) } });
}
