/**
 * ============================================================================
 * SISTEMA DE GESTÃO E AVISO DE ENCOMENDAS — CONDOMÍNIO TORRES DE SAN TELMO
 * Backend API em Google Apps Script (Google Sheets + Google Drive)
 * ============================================================================
 *
 * COMO IMPLANTAR:
 * 1. Acesse https://script.google.com e crie um Novo Projeto.
 * 2. Apague o conteúdo padrão e cole todo este arquivo em `Code.gs`.
 * 3. Clique em "Implantar" > "Nova implantação".
 * 4. Em "Selecionar tipo", escolha "App da Web".
 * 5. Configure:
 *    - Executar como: "Eu" (sua conta Google)
 *    - Quem pode acessar: "Qualquer pessoa"
 * 6. Clique em "Implantar", autorize as permissões (Planilhas e Drive) e
 *    copie a URL do App da Web gerada (terminada em `/exec`).
 * 7. Cole essa URL na constante `APPS_SCRIPT_URL` no topo do `<script>` dos
 *    arquivos `index.html` e `retirada.html`.
 */

const SPREADSHEET_ID = '1xhjjERWZm1XdzYOmG_qhmtOHFyaKHc5o1Dpm2XdwJ58';
const DRIVE_FOLDER_ID = '1Uhn53WgsRgaF_AufXQjNXi1gtIsamfUf';

const ABA_MORADORES = 'Moradores';
const ABA_ENCOMENDAS = 'Encomendas';
const TIMEZONE = 'America/Sao_Paulo';

const CABECALHOS_ENCOMENDAS = [
  'ID_Unico',
  'Data_Chegada',
  'Bloco',
  'Apartamento',
  'Morador',
  'Telefone',
  'URL_Foto',
  'Data_Limite',
  'Status',
  'Data_Hora_Retirada'
];

/**
 * Roteador HTTP GET (leituras sem preflight CORS)
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || 'ping').trim();

    if (action === 'ping') {
      return responderJson_({
        ok: true,
        condominio: 'Condomínio Torres de San Telmo',
        mensagem: 'API de Encomendas operacional.'
      });
    }

    if (action === 'getMoradores') {
      const moradores = listarMoradores_();
      return responderJson_({ ok: true, moradores: moradores });
    }

    if (action === 'getPendentes') {
      const pendentes = listarEncomendasPendentes_();
      return responderJson_({ ok: true, pendentes: pendentes });
    }

    if (action === 'getEncomenda') {
      const id = String(params.id || '').trim();
      if (!id) {
        return responderJson_({ ok: false, error: 'Parâmetro "id" da encomenda não informado.' });
      }
      const encomenda = buscarEncomendaPorId_(id);
      if (!encomenda) {
        return responderJson_({ ok: false, error: 'Encomenda não encontrada para o código informado.' });
      }
      return responderJson_({ ok: true, encomenda: encomenda });
    }

    return responderJson_({ ok: false, error: 'Ação GET desconhecida: ' + action });
  } catch (err) {
    return responderJson_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

/**
 * Roteador HTTP POST (escritas usando Content-Type: text/plain;charset=utf-8 para evitar preflight CORS)
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return responderJson_({ ok: false, error: 'Corpo da requisição vazio.' });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = String(payload.action || '').trim();

    if (action === 'novaEncomenda') {
      const resultado = registrarNovaEncomenda_(payload);
      return responderJson_(resultado);
    }

    if (action === 'confirmarRetirada' || action === 'baixaManual') {
      const resultado = registrarRetirada_(payload);
      return responderJson_(resultado);
    }

    return responderJson_({ ok: false, error: 'Ação POST desconhecida: ' + action });
  } catch (err) {
    return responderJson_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

/**
 * Lê a aba `Moradores` a partir da linha 4, aplicando fill-down na coluna B (`Torre_AP`),
 * separando `Bloco` e `Apartamento` por `_` e filtrando linhas sem `Nome` (col G) ou `Telefone` (col I).
 */
function listarMoradores_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = obterAbaPorNome_(ss, ABA_MORADORES);

  if (!sheet) {
    throw new Error('Aba "' + ABA_MORADORES + '" não encontrada na planilha.');
  }

  const ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 4) {
    return [];
  }

  // Lê da linha 4 até a última linha, colunas A (1) até I (9)
  const dados = sheet.getRange(4, 1, ultimaLinha - 3, 9).getDisplayValues();
  const moradores = [];
  const vistos = {};
  let ultimoTorreAp = '';

  for (let i = 0; i < dados.length; i++) {
    const linha = dados[i];

    // Coluna B (índice 1): Torre_AP (células mescladas — propaga o último valor não vazio)
    const valorColunaB = String(linha[1] || '').trim();
    if (valorColunaB !== '') {
      ultimoTorreAp = valorColunaB;
    }

    if (!ultimoTorreAp || ultimoTorreAp.indexOf('_') === -1) {
      continue;
    }

    // Coluna G (índice 6): Nome | Coluna I (índice 8): Telefone
    const nome = String(linha[6] || '').trim();
    const telefone = String(linha[8] || '').trim();
    const telefoneDigitos = telefone.replace(/\D/g, '');

    // Ignorar linhas onde Nome ou Telefone estejam vazios
    if (!nome || !telefone || !telefoneDigitos) {
      continue;
    }

    const partes = ultimoTorreAp.split('_');
    const bloco = String(partes[0] || '').trim();
    const apartamento = String(partes.slice(1).join('_') || '').trim();

    if (!bloco || !apartamento) {
      continue;
    }

    const chaveUnica = [bloco, apartamento, nome.toLowerCase(), telefoneDigitos].join('|');
    if (vistos[chaveUnica]) {
      continue;
    }
    vistos[chaveUnica] = true;

    moradores.push({
      bloco: bloco,
      apartamento: apartamento,
      nome: nome,
      telefone: telefone
    });
  }

  return moradores;
}

/**
 * Registra nova encomenda: salva foto no Google Drive com leitura pública por link,
 * gera URL thumbnail `w1000`, cria ID único e grava na aba `Encomendas`.
 */
function registrarNovaEncomenda_(payload) {
  const bloco = String(payload.bloco || '').trim();
  const apartamento = String(payload.apartamento || '').trim();
  const morador = String(payload.morador || '').trim();
  const telefone = String(payload.telefone || '').trim();
  const dataLimite = String(payload.dataLimite || '').trim();
  const imagemBase64 = String(payload.imagemBase64 || '').trim();

  if (!bloco || !apartamento || !morador || !telefone) {
    throw new Error('Preencha Bloco, Apartamento, Morador e Telefone.');
  }
  if (!imagemBase64) {
    throw new Error('A foto da encomenda é obrigatória.');
  }
  if (!dataLimite) {
    throw new Error('O prazo limite de retirada é obrigatório.');
  }

  // 1. Upload da foto comprimida no Google Drive (fora do lock da planilha para menor contenção)
  const idUnico = gerarIdUnico_();
  const base64Limpo = imagemBase64.replace(/^data:image\/[a-zA-Z0-9+.-]+;base64,/, '');
  const bytes = Utilities.base64Decode(base64Limpo);
  const nomeArquivo = 'encomenda_B' + sanitizarNome_(bloco) + '_AP' + sanitizarNome_(apartamento) + '_' + idUnico + '.jpg';
  const blob = Utilities.newBlob(bytes, 'image/jpeg', nomeArquivo);

  const pasta = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const arquivo = pasta.createFile(blob);
  arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileId = arquivo.getId();
  const urlFoto = 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000';

  // 2. Escrita segura na aba `Encomendas` com LockService
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = garantirAbaEncomendas_(ss);

    const dataChegada = Utilities.formatDate(new Date(), TIMEZONE, 'dd/MM/yyyy HH:mm');
    const novaLinhaValores = [
      idUnico,
      dataChegada,
      bloco,
      apartamento,
      morador,
      telefone,
      urlFoto,
      dataLimite,
      'Pendente',
      ''
    ];

    const proximaLinha = sheet.getLastRow() + 1;
    const rangeLinha = sheet.getRange(proximaLinha, 1, 1, CABECALHOS_ENCOMENDAS.length);
    // Formato texto ('@') evita que o Google Sheets altere datas (DD/MM vs MM/DD), apartamentos ou telefones
    rangeLinha.setNumberFormat('@');
    rangeLinha.setValues([novaLinhaValores]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      idUnico: idUnico,
      urlFoto: urlFoto,
      dataChegada: dataChegada,
      dataLimite: dataLimite
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lista todas as encomendas com `Status = Pendente` (mais recentes primeiro).
 */
function listarEncomendasPendentes_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = garantirAbaEncomendas_(ss);

  const ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) {
    return [];
  }

  const dados = sheet.getRange(2, 1, ultimaLinha - 1, CABECALHOS_ENCOMENDAS.length).getDisplayValues();
  const pendentes = [];

  // Percorre de baixo para cima para retornar as encomendas mais recentes primeiro
  for (let i = dados.length - 1; i >= 0; i--) {
    const linha = dados[i];
    const idUnico = String(linha[0] || '').trim();
    const status = String(linha[8] || '').trim();

    if (!idUnico) continue;
    if (status.toLowerCase() !== 'pendente') continue;

    pendentes.push({
      idUnico: idUnico,
      dataChegada: String(linha[1] || '').trim(),
      bloco: String(linha[2] || '').trim(),
      apartamento: String(linha[3] || '').trim(),
      morador: String(linha[4] || '').trim(),
      telefone: String(linha[5] || '').trim(),
      urlFoto: String(linha[6] || '').trim(),
      dataLimite: String(linha[7] || '').trim(),
      status: 'Pendente',
      dataHoraRetirada: String(linha[9] || '').trim()
    });
  }

  return pendentes;
}

/**
 * Busca os dados de uma encomenda específica pelo `ID_Unico` (usado em `retirada.html`).
 */
function buscarEncomendaPorId_(idProcurado) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = garantirAbaEncomendas_(ss);

  const ultimaLinha = sheet.getLastRow();
  if (ultimaLinha < 2) {
    return null;
  }

  const dados = sheet.getRange(2, 1, ultimaLinha - 1, CABECALHOS_ENCOMENDAS.length).getDisplayValues();
  const alvo = String(idProcurado || '').trim().toUpperCase();

  for (let i = dados.length - 1; i >= 0; i--) {
    const linha = dados[i];
    const idLinha = String(linha[0] || '').trim().toUpperCase();
    if (idLinha === alvo) {
      return {
        idUnico: String(linha[0] || '').trim(),
        dataChegada: String(linha[1] || '').trim(),
        bloco: String(linha[2] || '').trim(),
        apartamento: String(linha[3] || '').trim(),
        morador: String(linha[4] || '').trim(),
        urlFoto: String(linha[6] || '').trim(),
        dataLimite: String(linha[7] || '').trim(),
        status: String(linha[8] || 'Pendente').trim(),
        dataHoraRetirada: String(linha[9] || '').trim()
      };
    }
  }

  return null;
}

/**
 * Confirma a retirada da encomenda (pelo morador ou baixa manual da portaria),
 * mudando `Status` para `Retirado` e gravando `Data_Hora_Retirada`.
 */
function registrarRetirada_(payload) {
  const idProcurado = String(payload.id || payload.idUnico || '').trim();
  if (!idProcurado) {
    throw new Error('ID da encomenda não informado.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = garantirAbaEncomendas_(ss);

    const ultimaLinha = sheet.getLastRow();
    if (ultimaLinha < 2) {
      return { ok: false, error: 'Encomenda não encontrada.' };
    }

    const dados = sheet.getRange(2, 1, ultimaLinha - 1, CABECALHOS_ENCOMENDAS.length).getDisplayValues();
    const alvo = idProcurado.toUpperCase();

    for (let i = dados.length - 1; i >= 0; i--) {
      const linha = dados[i];
      const idLinha = String(linha[0] || '').trim().toUpperCase();

      if (idLinha === alvo) {
        const statusAtual = String(linha[8] || '').trim();
        const retiradaExistente = String(linha[9] || '').trim();

        if (statusAtual.toLowerCase() === 'retirado') {
          return {
            ok: true,
            jaRetirado: true,
            status: 'Retirado',
            dataHoraRetirada: retiradaExistente
          };
        }

        const numeroLinhaPlanilha = i + 2;
        const agoraFormatado = Utilities.formatDate(new Date(), TIMEZONE, 'dd/MM/yyyy HH:mm:ss');

        const rangeAtualizacao = sheet.getRange(numeroLinhaPlanilha, 9, 1, 2);
        rangeAtualizacao.setNumberFormat('@');
        rangeAtualizacao.setValues([['Retirado', agoraFormatado]]);
        SpreadsheetApp.flush();

        return {
          ok: true,
          jaRetirado: false,
          status: 'Retirado',
          dataHoraRetirada: agoraFormatado
        };
      }
    }

    return { ok: false, error: 'Encomenda não encontrada para o ID informado.' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Garante que a aba `Encomendas` exista e possua os cabeçalhos na linha 1 caso esteja vazia.
 */
function garantirAbaEncomendas_(ss) {
  let sheet = obterAbaPorNome_(ss, ABA_ENCOMENDAS);
  if (!sheet) {
    sheet = ss.insertSheet(ABA_ENCOMENDAS);
  }

  const ultimaLinha = sheet.getLastRow();
  let precisaCabecalho = (ultimaLinha === 0);

  if (!precisaCabecalho) {
    const primeiraLinha = sheet.getRange(1, 1, 1, CABECALHOS_ENCOMENDAS.length).getDisplayValues()[0];
    const textoPrimeiraLinha = primeiraLinha.join('').trim();
    if (textoPrimeiraLinha === '') {
      precisaCabecalho = true;
    }
  }

  if (precisaCabecalho) {
    const rangeCabecalho = sheet.getRange(1, 1, 1, CABECALHOS_ENCOMENDAS.length);
    rangeCabecalho.setNumberFormat('@');
    rangeCabecalho.setValues([CABECALHOS_ENCOMENDAS]);
    rangeCabecalho.setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * Busca uma aba pelo nome exato ou ignorando espaços extras e caixa alta/baixa.
 */
function obterAbaPorNome_(ss, nomeAlvo) {
  const exata = ss.getSheetByName(nomeAlvo);
  if (exata) return exata;

  const alvoNormalizado = String(nomeAlvo || '').trim().toLowerCase();
  const abas = ss.getSheets();
  for (let i = 0; i < abas.length; i++) {
    if (abas[i].getName().trim().toLowerCase() === alvoNormalizado) {
      return abas[i];
    }
  }
  return null;
}

/**
 * Gera um identificador curto, único e amigável para URLs (ex: `ST8M4K2A9F1C`).
 */
function gerarIdUnico_() {
  const sufixoTempo = Date.now().toString(36).toUpperCase().slice(-5);
  const aleatorio = Utilities.getUuid().replace(/-/g, '').toUpperCase().slice(0, 6);
  return 'ST' + sufixoTempo + aleatorio;
}

function sanitizarNome_(valor) {
  return String(valor || '').replace(/[^a-zA-Z0-9_-]/g, '');
}

function responderJson_(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}
