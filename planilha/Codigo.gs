/**
 * Script da planilha do casamento Júlia & Cleiton.
 * Recebe do site: confirmações de presença, presentes e recados do mural.
 * Cada tipo vai para uma aba própria (Confirmados_site, Presentes_site, Recados_site),
 * criada sozinha se não existir. As outras abas da planilha não são mexidas.
 */
const ABAS = {
  "Confirmados_site":  ["Data", "Nome", "Vai?", "Acompanhantes (qtd)", "Nomes dos acompanhantes", "WhatsApp"],
  "Presentes_site": ["Data", "Quem deu", "Presente", "Valor (R$)", "Forma", "Recado"],
  "Recados_site":   ["Data", "Nome", "Recado"]
};

function aba(nome) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(ABAS[nome]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ABAS[nome].length).setFontWeight("bold");
  }
  return sh;
}

// Evita que um texto comece com "=" e vire fórmula na planilha.
function limpa(v, max) {
  v = String(v == null ? "" : v).trim().slice(0, max || 500);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const agora = new Date();
    if (d.tipo === "presenca") {
      aba("Confirmados_site").appendRow([agora, limpa(d.nome, 120), d.vai === "sim" ? "Sim" : "Não",
        Number(d.qtd) || 0, limpa(d.acompanhantes, 1000), limpa(d.tel, 40)]);
    } else if (d.tipo === "presente") {
      aba("Presentes_site").appendRow([agora, limpa(d.nome, 120), limpa(d.presente, 120),
        Number(d.valor) || 0, d.forma === "cartao" ? "Cartão" : "Pix", limpa(d.recado, 500)]);
    } else if (d.tipo === "recado") {
      aba("Recados_site").appendRow([agora, limpa(d.nome, 120), limpa(d.texto, 500)]);
    }
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

// O site lê daqui os recados do mural (os mais novos primeiro).
// Para tirar um recado do mural, é só apagar a linha dele na aba "Recados_site".
function doGet() {
  Object.keys(ABAS).forEach(aba); // cria as abas que faltarem
  const sh = aba("Recados_site");
  const n = sh.getLastRow();
  let lista = [];
  if (n > 1) {
    lista = sh.getRange(2, 2, n - 1, 2).getValues()
      .filter(r => r[0] && r[1])
      .map(r => ({ nome: String(r[0]), texto: String(r[1]) }))
      .reverse().slice(0, 60);
  }
  return ContentService.createTextOutput(JSON.stringify(lista))
    .setMimeType(ContentService.MimeType.JSON);
}
