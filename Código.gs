/**
 * Configuração das colunas (Índice 0)
 */
const COL = {
  DO: 0, SMS_ENVIO: 1, DATA_DIST: 2, UNIDADE: 3, FUNC_RECEBEU: 4,
  MEDICO: 5, CRM: 6, DATA_OBITO: 7, FALECIDO: 8, PRONTUARIO: 9,
  UNIT_EMP: 10, FUNC_RET: 11, DATA_EMP: 12, TURNO_EMP: 13, OBS: 14
};

const LINHA_DADOS = 3; 
const ESTOQUE_MINIMO = 20; // Alerta quando (SAMIS + Livres) for menor que isso

// --- Configuração do Email Padrão ---
const EMAILS_PADRAO = "eventosvitais@portoalegre.rs.gov.br, L-obitos-samis@hcpa.edu.br, mhuf@hcpa.edu.br";
const TITULO_EMAIL = "Solicitação de Declarações de Óbito";

// --- CONFIGURAÇÃO DO LOG ---
const NOME_DB_LOTES = "DB_LOTES_DO_SYSTEM_HIDDEN";

function getDbLotesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NOME_DB_LOTES);
  if (!sheet) {
    sheet = ss.insertSheet(NOME_DB_LOTES);
    sheet.hideSheet(); // Fica oculta pro usuário comum
    // Cabeçalho: ID, Data Criação, Status, JSON_DOS, Resumo
    sheet.appendRow(["ID", "DATA_CRIACAO", "STATUS", "DADOS_JSON", "RESUMO"]);
  }
  return sheet;
}

function onOpen() {
  // 1. Cria o menu (mantido igual)
  SpreadsheetApp.getUi()
    .createMenu('📋 SISTEMA D.O.')
    .addItem('🖥️ Abrir Painel de Controle', 'showSidebar')
    .addSeparator()
    .addItem('❓ Guia de Ajuda / Treinamento', 'showHelp')
    .addToUi();

  // 2. Executa a organização das abas
  configurarAbasAnuais();
}

/**
 * Garante que a aba 2026 esteja visível e ativa, ocultando outros anos.
 */
function configurarAbasAnuais() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abas = ss.getSheets();
  const anoAlvo = "2026";

  // Primeiro, garante que a aba 2026 esteja visível e ativa
  let sheetAlvo = ss.getSheetByName(anoAlvo);
  if (sheetAlvo) {
    sheetAlvo.showSheet();
    ss.setActiveSheet(sheetAlvo);
  }

  // Depois, oculta as outras abas que seguem o padrão de ano (ex: 2025)
  // Mas não oculta abas de sistema como a DB_LOTES
  abas.forEach(s => {
    let nome = s.getName();
    if (/^20\d{2}$/.test(nome) && nome !== anoAlvo) {
      s.hideSheet();
    }
  });
}

function showSidebar() {
  const html = HtmlService.createTemplateFromFile('Sidebar')
    .evaluate().setTitle('Gestão de Declarações de Óbito').setWidth(480); // Um pouco mais largo
  SpreadsheetApp.getUi().showSidebar(html);
}

// --- NOVA FUNÇÃO PARA ABRIR O GUIA ---
function showHelp() {
  const html = HtmlService.createTemplateFromFile('Ajuda')
    .evaluate()
    .setTitle('Treinamento - Sistema D.O. HCPA')
    .setWidth(850)
    .setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(html, 'Guia de Treinamento');
}

function isSheetValida(sheetName) {
  const nome = sheetName.toLowerCase().trim();

  // 1. NOVO PADRÃO ANUAL: Aceita abas com 4 dígitos numéricos que comecem com 20 (ex: 2024, 2025, 2026, 2030)
  if (/^20\d{2}$/.test(nome)) return true;

  // 2. PADRÃO ANTIGO (Mensal): Mantido como precaução para não perder os dados 
  // das abas antigas caso elas continuem existindo no arquivo.
  const lista = ['janeiro/26', 'fevereiro/26', 'dezembro/25', 'novembro/2025', 'outubro/2025', 'dezembro/2025', 'outubro/25', 'novembro/25'];
  if (lista.includes(nome)) return true;
  
  return /(janeiro|fevereiro|março|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro).*(2026|26)$/.test(nome);
}

// Resolve o bug de fuso horário jogando a data para 12h00 local
function ajustarData(dataString) {
  if (!dataString) return "";
  const partes = dataString.split('-');
  return new Date(partes[0], partes[1] - 1, partes[2], 12, 0, 0);
}

// --- DASHBOARD E DADOS ---

function getDashboardData() {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  
  let stats = {
    hcpa: 0, samis: 0, setoresTotal: 0, 
    setoresLivres: 0, setoresUsadas: 0, anuladas: 0,
    porSetor: {},
    alertaEstoque: false 
  };

  sheets.forEach(sheet => {
    if (!isSheetValida(sheet.getName())) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < LINHA_DADOS) return;

    const data = sheet.getRange(LINHA_DADOS, 1, lastRow - LINHA_DADOS + 1, 15).getValues();

    data.forEach(row => {
      const doNum = row[COL.DO];
      const smsEnvio = row[COL.SMS_ENVIO];
      const dataDist = row[COL.DATA_DIST];
      const unidade = row[COL.UNIDADE];
      const dataObito = row[COL.DATA_OBITO];
      
      const checkAnulada = [row[5], row[6], row[7], row[8], row[9]].join(" ").toUpperCase();
      const isAnulada = checkAnulada.includes("ANULAD");

      if (doNum && doNum !== "") {
        if (smsEnvio && smsEnvio !== "") return; 

        stats.hcpa++;

        if (!dataDist || dataDist === "") {
          stats.samis++;
        } else {
          stats.setoresTotal++;
          if (isAnulada) {
            stats.anuladas++;
          } else {
            let setorKey = unidade ? String(unidade).trim().toUpperCase() : "S/ SETOR";
            if (!stats.porSetor[setorKey]) stats.porSetor[setorKey] = { livres: 0, usadas: 0 };

            if (!dataObito || dataObito === "") {
              stats.setoresLivres++;
              stats.porSetor[setorKey].livres++;
            } else {
              stats.setoresUsadas++;
              stats.porSetor[setorKey].usadas++;
            }
          }
        }
      }
    });
  });

  const listaSetores = Object.keys(stats.porSetor).map(k => ({ 
    nome: k, livres: stats.porSetor[k].livres, usadas: stats.porSetor[k].usadas, 
    total: stats.porSetor[k].livres + stats.porSetor[k].usadas
  })).sort((a,b) => b.total - a.total);

  // --- NOVA LÓGICA DO ALERTA (SOMA SAMIS + LIVRES) ---
  if ((stats.samis + stats.setoresLivres) < ESTOQUE_MINIMO) {
    stats.alertaEstoque = true;
  }
  // ---------------------------------------------------

  return { ...stats, setores: listaSetores };
}

/**
 * ATUALIZADO: Filtro para o Wizard de SMS pegar as Anuladas
 */
function getAnuladasParaEnvio() {
  return buscarDosGeral((row) => {
    // Verifica texto "ANULADA" nas colunas relevantes (Principalmente Médico/F/5)
    const textoLinha = [row[5], row[6], row[7], row[8], row[9]].join(" ").toUpperCase();
    const isAnulada = textoLinha.includes("ANULAD");
    
    // Regra: Tem DO (A), Não enviou SMS (B), Foi Distribuída (C) e Tem marcação de anulada
    return (row[0] && !row[1] && row[2] && isAnulada);
  });
}

// Retorna DOs válidas (Usadas) para envio
function getDosParaEnvioSMS() {
  return buscarDosGeral((row) => {
    // A e C preenchidos, B vazio, H preenchido, NÃO ANULADA
    const isAnulada = [row[5], row[6], row[7], row[8], row[9]].join(" ").toUpperCase().includes("ANULAD");
    return (row[0] && !row[1] && row[2] && row[7] && !isAnulada);
  });
}

// Helper de busca
function buscarDosGeral(criterioFn) {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  let lista = [];
  sheets.forEach(sheet => {
    if (!isSheetValida(sheet.getName())) return;
    const last = sheet.getLastRow();
    if (last < LINHA_DADOS) return;
    const data = sheet.getRange(LINHA_DADOS, 1, last - LINHA_DADOS + 1, 15).getValues();
    data.forEach(row => {
      if (criterioFn(row)) lista.push(String(row[0]));
    });
  });
  return lista.sort();
}

// Busca simples para preenchimento
function getDosDisponiveis() {
  return buscarDosGeral((row) => row[0] && !row[1]);
}

// --- RELATÓRIOS E ENVIO ---

/**
 * Gera PDF temporário com visual PROFISSIONAL e retorna URL para preview
 */
function gerarRelatorioPDF(listaValid, listaAnulad) {
  const todasDOs = [...listaValid, ...listaAnulad];
  if (todasDOs.length === 0) throw new Error("Nenhuma DO selecionada.");

  // Coleta dados (AGORA JÁ VÊM ORDENADOS PELA FUNÇÃO ANTERIOR)
  const dadosCompletos = coletarDadosDasDOs(todasDOs);
  
  const total = dadosCompletos.length;
  const dataHoje = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

  // Monta HTML do Relatório com CSS Melhorado
  let html = `
    <html>
      <head>
        <style>
          @page { margin: 25px; size: A4 portrait; }
          body { 
            font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif; 
            font-size: 11px; 
            color: #333;
            line-height: 1.4;
          }
          
          /* Cabeçalho */
          .header { 
            text-align: center; 
            margin-bottom: 25px; 
            border-bottom: 2px solid #004a80; /* Azul HCPA */
            padding-bottom: 10px;
          }
          .header h1 { 
            margin: 0; 
            font-size: 16px; 
            color: #004a80; 
            text-transform: uppercase; 
            letter-spacing: 0.5px;
          }
          .header p { 
            margin: 4px 0 0 0; 
            font-size: 10px; 
            color: #666; 
            font-weight: normal;
          }
          
          /* Resumo */
          .meta-info {
            display: flex;
            justify-content: space-between;
            margin-bottom: 15px;
            font-size: 10px;
            font-weight: bold;
            background-color: #f1f3f4;
            padding: 8px;
            border-radius: 4px;
          }

          /* Tabela */
          table { 
            width: 100%; 
            border-collapse: collapse; 
            margin-top: 5px; 
          }
          th { 
            background-color: #005f9e; 
            color: white; 
            font-weight: bold; 
            padding: 8px 6px; 
            font-size: 9px; 
            text-transform: uppercase; 
            text-align: left;
            border: 1px solid #005f9e;
          }
          td { 
            padding: 6px; 
            border: 1px solid #dee2e6; 
            font-size: 10px;
            vertical-align: middle;
          }
          
          /* Efeito Zebrado */
          tr:nth-child(even) { background-color: #f8f9fa; }
          
          /* Colunas Específicas */
          .col-do { font-weight: bold; color: #000; width: 60px; text-align: center; }
          .col-crm { width: 50px; text-align: center; }
          .col-data { width: 70px; text-align: center; }
          .col-pront { width: 70px; text-align: center; }
          
          /* Rodapé */
          .footer { 
            position: fixed; 
            bottom: 0; 
            left: 0; 
            right: 0;
            height: 20px;
            font-size: 8px; 
            text-align: right; 
            color: #999;
            border-top: 1px solid #eee;
            padding-top: 5px;
          }
        </style>
      </head>
      <body>
        <div class="header">
          <h1>Relatório de Entrega - Declarações de Óbito</h1>
          <p>Hospital de Clínicas de Porto Alegre - SAMIS / Eventos Vitais</p>
        </div>
        
        <div class="meta-info">
          <span>DESTINO: SMS / EVENTOS VITAIS</span>
          <span>TOTAL DE GUIAS: ${total}</span>
        </div>

        <table>
          <thead>
            <tr>
              <th style="text-align:center">Nº D.O.</th>
              <th>MÉDICO</th>
              <th style="text-align:center">CRM</th>
              <th style="text-align:center">DATA ÓBITO</th>
              <th>NOME DO FALECIDO</th>
              <th style="text-align:center">PRONTUÁRIO</th>
            </tr>
          </thead>
          <tbody>`;
          
  dadosCompletos.forEach(d => {
    // Formata datas
    let dtObito = d.dtObito instanceof Date ? Utilities.formatDate(d.dtObito, Session.getScriptTimeZone(), "dd/MM/yyyy") : (d.dtObito || "-");
    
    // Tratamento visual para ANULADAS (se o nome do médico contiver "ANULADA")
    let styleRow = "";
    if (d.medico && d.medico.toString().toUpperCase().includes("ANULAD")) {
        styleRow = "color: #d32f2f; font-style: italic;"; // Vermelho escuro para destacar
    }

    html += `<tr style="${styleRow}">
      <td class="col-do">${d.do}</td>
      <td>${d.medico || ""}</td>
      <td class="col-crm">${d.crm || ""}</td>
      <td class="col-data">${dtObito}</td>
      <td>${d.falecido || ""}</td>
      <td class="col-pront">${d.pront || ""}</td>
    </tr>`;
  });

  html += `</tbody></table>
    <div class="footer">
       Gerado via Sistema D.O. HCPA em ${dataHoje}
    </div>
  </body></html>`;

  // Cria PDF temporário
  const blob = HtmlService.createHtmlOutput(html).getAs('application/pdf');
  blob.setName(`Relatorio_DOs_${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmm")}.pdf`);
  
  const arquivo = DriveApp.createFile(blob);
  arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  // Retorna ID para o frontend usar
  return { url: arquivo.getUrl(), id: arquivo.getId() };
}

/**
 * Função Mestra: Envia Email e Atualiza Planilha
 * @param {Object} form - Dados do formulário (to, subject, body)
 * @param {Array} listaDOs - IDs das DOs válidas e anuladas
 * @param {String} pdfId - ID do PDF gerado anteriormente
 * @param {Array} uploads - Array de objetos {name, mimeType, base64}
 */
/**
 * ATUALIZADO: Função Mestra de Envio
 * Agora marca como "PENDENTE" e salva no Log
 */
function enviarEmailEAtualizar(form, listaDOs, pdfId, uploads) {
  try {
    const anexos = [];
    
    // 1. Pega o PDF gerado
    if (pdfId) {
      const pdfFile = DriveApp.getFileById(pdfId);
      anexos.push(pdfFile.getAs('application/pdf'));
    }

    // 2. Processa Uploads
    if (uploads && uploads.length > 0) {
      uploads.forEach(u => {
        const decoded = Utilities.base64Decode(u.base64);
        const blob = Utilities.newBlob(decoded, u.mimeType, u.name);
        anexos.push(blob);
      });
    }

    // 3. Envia Email
    GmailApp.sendEmail(form.to, form.subject, form.body, {
      attachments: anexos,
      name: 'SAMIS HCPA'
    });

    // 4. MUDANÇA: Registra Lote como PENDENTE e trava as DOs nas planilhas
    const idLote = new Date().getTime().toString(); // ID único
    
    // Trava na planilha com texto "PENDENTE" para não ser usada de novo
    registrarEnvioSMS_Interno(listaDOs, "PENDENTE");
    
    // Salva no Log
    const db = getDbLotesSheet();
    const dadosParaSalvar = JSON.stringify(listaDOs);
    const resumo = `Qtd: ${listaDOs.length} DOs`;
    
    db.appendRow([
      idLote, 
      new Date(), 
      "PENDENTE", 
      dadosParaSalvar, 
      resumo
    ]);
    
    // Limpeza
    if (pdfId) DriveApp.getFileById(pdfId).setTrashed(true);

    return "Sucesso! Lote enviado e aguardando aprovação da SMS.";

  } catch (e) {
    throw new Error("Erro ao enviar: " + e.message);
  }
}

// --- Helpers Internos ---

function coletarDadosDasDOs(listaDOs) {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  let resultado = [];
  
  sheets.forEach(sheet => {
    if (!isSheetValida(sheet.getName())) return;
    const last = sheet.getLastRow();
    if (last < LINHA_DADOS) return;
    const data = sheet.getRange(LINHA_DADOS, 1, last - LINHA_DADOS + 1, 15).getValues();
    
    data.forEach(row => {
      if (listaDOs.includes(String(row[0]))) {
        resultado.push({
          do: row[COL.DO],
          medico: row[COL.MEDICO],
          crm: row[COL.CRM],
          dtObito: row[COL.DATA_OBITO],
          falecido: row[COL.FALECIDO],
          pront: row[COL.PRONTUARIO]
        });
      }
    });
  });

  // --- MUDANÇA AQUI: Ordenação Numérica ---
  // Ordena o array 'resultado' baseado no número da DO (convertendo para Inteiro)
  return resultado.sort((a, b) => {
    const doA = parseInt(a.do, 10) || 0;
    const doB = parseInt(b.do, 10) || 0;
    return doA - doB;
  });
}

/**
 * MANTIDA (Com leve ajuste lógico implícito):
 * Se 'dataEnvio' for string "PENDENTE", escreve a string.
 * Se for Date, escreve Date.
 */
function registrarEnvioSMS_Interno(listaDOs, valorParaGravar) {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  sheets.forEach(sheet => {
    if (!isSheetValida(sheet.getName())) return;
    let lastRow = sheet.getLastRow();
    if (lastRow < LINHA_DADOS) return;
    
    let range = sheet.getRange(LINHA_DADOS, 1, lastRow - LINHA_DADOS + 1, 15);
    let values = range.getValues();
    let mudou = false;

    for (let i = 0; i < values.length; i++) {
      if (listaDOs.includes(String(values[i][COL.DO]))) {
        // Se já tiver data final (não PENDENTE), não mexe, salvo se forçado
        values[i][COL.SMS_ENVIO] = valorParaGravar;
        mudou = true;
      }
    }
    if (mudou) range.setValues(values);
  });
}

// Funções padrão (Cadastrar, Distribuir, Registrar Óbito e Busca) mantidas iguais ao anterior...
function cadastrarLote(inicio, fim) {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (!isSheetValida(ws.getName())) throw new Error(`Aba "${ws.getName()}" inválida.`);
  const start = parseInt(inicio), end = parseInt(fim);
  const dadosAtuais = ws.getRange(LINHA_DADOS, 1, ws.getLastRow(), 1).getValues().flat();
  const novos = [];
  for (let i = start; i <= end; i++) {
    if (!dadosAtuais.includes(i) && !dadosAtuais.includes(String(i))) {
      let l = new Array(15).fill(""); l[0] = i; novos.push(l);
    }
  }
  if (novos.length > 0) { ws.getRange(ws.getLastRow()+1,1,novos.length,15).setValues(novos); return "Lote gerado."; }
  return "Nenhuma DO criada.";
}
function distribuirKit(doI, qtd, un, func, dt) {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if (!isSheetValida(ws.getName())) throw new Error("Aba inválida.");
  
  // USA A NOVA FUNÇÃO AQUI:
  const dF = ajustarData(dt);
  const sDO = parseInt(doI), q = parseInt(qtd);
  
  const rg = ws.getRange(LINHA_DADOS, 1, ws.getLastRow(), 15);
  const vals = rg.getValues();
  let cnt = 0;

  for (let i = 0; i < vals.length; i++) {
    let d = parseInt(vals[i][0]);
    
    // Verifica se a D.O. está dentro do intervalo solicitado
    if (d >= sDO && d < (sDO + q)) {
      
      // Validação: Verifica se as colunas C (índice 2), D (3) ou E (4) já têm dados
      const jaTemData = vals[i][2] !== "";
      const jaTemUnidade = vals[i][3] !== "";
      const jaTemFuncionario = vals[i][4] !== "";
      const jaFoiEnviada = vals[i][1] !== ""; // Coluna B (SMS_ENVIO)

      if (jaTemData || jaTemUnidade || jaTemFuncionario || jaFoiEnviada) {
        throw new Error(`A D.O. ${d} já foi distribuída ou possui registros. Favor revisar o intervalo.`);
      }

      // Se passou na validação, preenche os dados
      vals[i][2] = dF;   // Coluna C
      vals[i][3] = un;   // Coluna D
      vals[i][4] = func; // Coluna E
      cnt++;
    }
  }

  if (cnt > 0) { 
    rg.setValues(vals); 
    return `${cnt} distribuídas com sucesso.`; 
  }
  
  throw new Error("Intervalo de D.O.s não encontrado na aba atual.");
}
function registrarObito(dados) {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const alvo = String(dados.doNumero);
  
  for(let s=0;s<sheets.length;s++){
    let sh = sheets[s];
    if(!isSheetValida(sh.getName())) continue;
    
    let last = sh.getLastRow();
    if(last < LINHA_DADOS) continue;
    
    let rg = sh.getRange(LINHA_DADOS, 1, last-LINHA_DADOS+1, 15);
    let vals = rg.getValues();
    
    for(let i=0; i<vals.length; i++){
      if(String(vals[i][0]) === alvo && !vals[i][1]){
        
        // USA A NOVA FUNÇÃO AQUI TAMBÉM:
        vals[i][7] = ajustarData(dados.dataObito);
        
        vals[i][8] = dados.falecido;
        vals[i][9] = dados.prontuario;
        vals[i][5] = dados.medico;
        vals[i][6] = dados.crm;
        vals[i][11] = dados.funcionario;
        vals[i][13] = dados.turno;
        
        if(dados.isEmprestimo){ 
          vals[i][10] = dados.unidadeEmp; 
          vals[i][12] = ajustarData(dados.dataEmp); // E AQUI
        }
        
        rg.setValues(vals);
        return `Registrado na DO ${alvo} (${sh.getName()}).`;
      }
    }
  }
  throw new Error("DO não encontrada/já enviada.");
}
function buscarDados(termo) {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  if(!isSheetValida(ws.getName())) return [];
  const last = ws.getLastRow();
  if(last<LINHA_DADOS) return [];
  const dados = ws.getRange(LINHA_DADOS, 1, last-LINHA_DADOS+1, 15).getDisplayValues();
  if(!termo) return dados.slice(0,20);
  termo = termo.toLowerCase();
  return dados.filter(r => String(r[0]).includes(termo) || String(r[8]).toLowerCase().includes(termo) || String(r[5]).toLowerCase().includes(termo)).slice(0,20);
}
/**
 * NOVA FUNÇÃO: Anula uma D.O. escrevendo no campo NOME MÉDICO (Coluna F)
 * Preserva o texto existente em preto e adiciona "ANULADA" em vermelho negrito.
 */
function anularGuia(doNumero) {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const alvo = String(doNumero).trim();
  
  for (let s = 0; s < sheets.length; s++) {
    let sheet = sheets[s];
    if (!isSheetValida(sheet.getName())) continue;
    
    const lastRow = sheet.getLastRow();
    if (lastRow < LINHA_DADOS) continue;
    
    // Busca na coluna A (índice 1 no getRange)
    const rangeDO = sheet.getRange(LINHA_DADOS, 1, lastRow - LINHA_DADOS + 1, 1).getValues().flat();
    const index = rangeDO.findIndex(val => String(val) === alvo);
    
    if (index !== -1) {
      const row = LINHA_DADOS + index;
      
      // Verifica se já foi enviada SMS (Col B, indice 2)
      const rangeSMS = sheet.getRange(row, 2);
      if (rangeSMS.getValue()) {
        throw new Error("Esta D.O. já foi enviada para a SMS e não pode ser anulada aqui.");
      }
      
      // Célula do Médico (Col F, indice 6)
      const cellMedico = sheet.getRange(row, 6);
      const valorAtual = cellMedico.getValue().toString();
      
      // Evita duplicidade
      if (valorAtual.toUpperCase().includes("ANULADA")) {
        return "Esta D.O. já estava marcada como anulada.";
      }

      if (valorAtual && valorAtual.trim() !== "") {
        // MISTURA: Mantém texto antigo (preto) + " ANULADA" (vermelho)
        const novoTexto = valorAtual + " ANULADA";
        const richText = SpreadsheetApp.newRichTextValue()
          .setText(novoTexto)
          .setTextStyle(0, valorAtual.length, SpreadsheetApp.newTextStyle().setForegroundColor("black").setBold(false).build())
          .setTextStyle(valorAtual.length, novoTexto.length, SpreadsheetApp.newTextStyle().setForegroundColor("red").setBold(true).build())
          .build();
        cellMedico.setRichTextValue(richText);
      } else {
        // SIMPLES: Apenas "ANULADA" em vermelho
        cellMedico.setValue("ANULADA").setFontColor("red").setFontWeight("bold");
      }
      
      return `D.O. ${alvo} marcada como ANULADA na aba ${sheet.getName()}.`;
    }
  }
  throw new Error("D.O. não encontrada no estoque ativo.");
}

// --- NOVAS FUNÇÕES PARA O CARD DE ENVIOS ANTERIORES ---

function getLotesPendentes() {
  const sheet = getDbLotesSheet();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  
  // Pega colunas A, B, C, E (ID, Data, Status, Resumo)
  // Ignora D (JSON) para não pesar o tráfego de dados, pegamos só se precisar
  const dados = sheet.getRange(2, 1, last - 1, 5).getValues();
  
  // Filtra só os Pendentes e retorna formatado
  // Retorna os mais recentes primeiro
  return dados
    .filter(r => r[2] === "PENDENTE")
    .map(r => ({
      id: r[0],
      data: Utilities.formatDate(new Date(r[1]), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
      status: r[2],
      resumo: r[4]
    }))
    .reverse(); 
}

function atualizarStatusLote(idLote, novoStatus) {
  const db = getDbLotesSheet();
  const dados = db.getDataRange().getValues();
  
  // 1. Encontrar o Lote
  let rowIndex = -1;
  let listaDOs = [];
  
  for(let i=1; i<dados.length; i++){
    if(String(dados[i][0]) === String(idLote)){
      rowIndex = i + 1; // +1 porque array começa em 0 e planilha em 1
      listaDOs = JSON.parse(dados[i][3]); // Coluna D tem o JSON
      break;
    }
  }
  
  if(rowIndex === -1) throw new Error("Lote não encontrado.");
  
  // 2. Aplicar lógica nas planilhas de DOs
  if (novoStatus === "AUTORIZADO") {
    // Substitui "PENDENTE" pela DATA DE HOJE
    registrarEnvioSMS_Interno(listaDOs, new Date());
  } else if (novoStatus === "NEGADO") {
    // Limpa a coluna SMS_ENVIO (volta a ser "")
    registrarEnvioSMS_Interno(listaDOs, "");
  }
  
  // 3. Atualizar Status no Log
  db.getRange(rowIndex, 3).setValue(novoStatus); // Coluna C é Status
  
  return `Lote ${novoStatus === 'AUTORIZADO' ? 'aprovado' : 'cancelado'} com sucesso.`;
}

/**
 * Busca o histórico de lotes já processados (Autorizados ou Negados)
 */
function getHistoricoEnvios() {
  const sheet = getDbLotesSheet();
  const last = sheet.getLastRow();
  if (last < 2) return []; // Se só tem cabeçalho, retorna vazio
  
  // Pega colunas A(0) até E(4)
  const dados = sheet.getRange(2, 1, last - 1, 5).getValues();
  
  // Filtra o que NÃO é pendente e ordena do mais recente pro mais antigo
  return dados
    .filter(r => r[2] !== "PENDENTE") 
    .map(r => ({
      id: r[0],
      data: Utilities.formatDate(new Date(r[1]), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
      status: r[2], // "AUTORIZADO" ou "NEGADO"
      resumo: r[4]
    }))
    .reverse(); // Inverte para o mais novo aparecer em cima
}
