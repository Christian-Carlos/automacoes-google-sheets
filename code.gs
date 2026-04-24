/*************************************************
 SISTEMA OFICIAL LISTAGERAL
 ULTRA ESTRUTURADO + LOCK
 CPF + RG + FINAL 6 DIGITOS + TELEFONE + LINK FOTO
*************************************************/

/* ================= CONFIGURAÇÃO ================= */

const NOME_ABA = "Listageral";
const ID_PASTA_FOTO = "COLOQUE_AQUI_O_ID_DA_PASTA_FOTOS";

/* ===== COLUNAS (ALTERAR APENAS AQUI SE PRECISAR) ===== */

const COL_CPF = 4;        // D
const COL_FOTO = 6;       // F
const COL_TELEFONE = 14;  // N
const COL_FINALCPF = 16;  // P
const COL_LINK = 17;      // Q


/* ================= PROCESSAMENTO AUTOMÁTICO ================= */

function processarListageral() {

  const lock = LockService.getDocumentLock();

  try {

    lock.waitLock(30000);

    const sheet = SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(NOME_ABA);

    const ultimaLinha = sheet.getLastRow();
    if (ultimaLinha < 2) return;

    const ultimaColuna = sheet.getLastColumn();
    const range = sheet.getRange(2, 1, ultimaLinha - 1, ultimaColuna);
    const dados = range.getValues();

    const pasta = DriveApp.getFolderById(ID_PASTA_FOTO);

    for (let i = 0; i < dados.length; i++) {
      const linha = i + 2;
      processarLinha(sheet, linha, dados[i], pasta);
    }

  } catch (erro) {

    Logger.log("Erro: " + erro.message);

  } finally {

    lock.releaseLock();
  }
}


/* ================= ON EDIT ================= */

function onEdit(e) {

  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== NOME_ABA) return;
  if (e.range.getRow() < 2) return;

  const pasta = DriveApp.getFolderById(ID_PASTA_FOTO);

  const row = sheet
    .getRange(e.range.getRow(), 1, 1, sheet.getLastColumn())
    .getValues()[0];

  processarLinha(sheet, e.range.getRow(), row, pasta);
}


/* ================= PROCESSAMENTO LINHA ================= */

function processarLinha(sheet, linha, row, pasta) {

  /* ===== CPF OU RG ===== */
  const documento = row[COL_CPF - 1];

  if (documento) {

    const numeros = documento.toString().replace(/\D/g, "");

    // CPF - 11 dígitos
    if (numeros.length === 11) {

      const formatado = numeros.replace(
        /(\d{3})(\d{3})(\d{3})(\d{2})/,
        "$1.$2.$3-$4"
      );

      sheet.getRange(linha, COL_CPF).setValue(formatado);

      // 🔥 ALTERADO: agora pega últimos 6
      sheet.getRange(linha, COL_FINALCPF)
        .setValue(numeros.slice(-6));
    }

    // RG - 10 dígitos
    else if (numeros.length === 10) {

      const formatado = numeros.replace(
        /(\d{2})(\d{3})(\d{3})(\d{2})/,
        "$1.$2.$3-$4"
      );

      sheet.getRange(linha, COL_CPF).setValue(formatado);

      // 🔥 ALTERADO: agora pega últimos 6
      sheet.getRange(linha, COL_FINALCPF)
        .setValue(numeros.slice(-6));
    }
  }


  /* ===== TELEFONE ===== */
  aplicarMascara(sheet, linha, row, COL_TELEFONE, 11,
    /(\d{2})(\d{1})(\d{4})(\d{4})/,
    "$1 $2 $3-$4"
  );


  /* ===== LINK FOTO ===== */
  const caminhoArquivo = row[COL_FOTO - 1];

  if (caminhoArquivo && !row[COL_LINK - 1]) {

    const nome = caminhoArquivo.toString().split("/").pop().trim();
    const arquivos = pasta.getFilesByName(nome);

    if (arquivos.hasNext()) {

      const id = arquivos.next().getId();

      sheet.getRange(linha, COL_LINK)
        .setValue("https://drive.google.com/uc?export=view&id=" + id);
    }
  }
}


/* ================= FUNÇÃO AUXILIAR ================= */

function aplicarMascara(sheet, linha, row, col, tamanho, regex, mascara) {

  const valor = row[col - 1];
  if (!valor) return;

  const numero = valor.toString().replace(/\D/g, "");

  if (numero.length === tamanho) {
    sheet.getRange(linha, col)
      .setValue(numero.replace(regex, mascara));
  }
}
