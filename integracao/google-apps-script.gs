/**
 * B.Cashback · Recebe os leads do quiz da landing page, grava no Google Sheets
 * e, ao confirmar o horário, cria a reunião no Google Agenda com um link do
 * Google Meet individual, que volta para a página e vai no convite por e-mail.
 *
 * Como instalar / atualizar:
 * 1. Abra a planilha > Extensões > Apps Script. Substitua o código por este arquivo.
 * 2. No editor, à esquerda: Serviços (+) > "Google Calendar API" > Adicionar.
 *    (Necessário para gerar o link do Meet.)
 * 3. Rode a função testarAgenda uma vez pelo editor e autorize as permissões.
 * 4. Implantar > Gerenciar implantações > lápis (editar) > Versão: "Nova versão" > Implantar.
 *    Assim a URL /exec continua a mesma que já está na landing page.
 *    Executar como: Eu. Quem pode acessar: Qualquer pessoa.
 *
 * Cada lead gera até duas linhas: etapa "lead_qualificado" (após o e-mail) e
 * "reuniao_agendada" (após confirmar o horário, já com o link da reunião).
 *
 * Para disparar a confirmação no WhatsApp, ligue sua automação (Zapier, Make,
 * n8n...) no gatilho "nova linha na planilha" com etapa = reuniao_agendada.
 */

var ABA = "Leads";
var AGENDA_ID = "primary";          // ou o ID de uma agenda específica do time
var CONVIDAR_LEAD = true;           // envia o convite do Google Agenda para o e-mail do lead
var COLUNAS = [
  "enviadoEm", "etapa", "leadId", "nome", "sobrenome", "whatsapp", "whatsappFormatado",
  "empresa", "segmento", "cargo", "faturamento", "email",
  "reuniaoData", "reuniaoHora", "reuniaoTexto", "reuniaoInicio", "reuniaoFim", "fuso",
  "meetingLink", "eventoId",
  "utm_source", "utm_medium", "utm_campaign", "utm_content", "utm_term",
  "pagina", "origem"
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var dados = JSON.parse(e.postData.contents);
    var cache = CacheService.getScriptCache();
    var chave = (dados.leadId || "") + ":" + dados.etapa;

    // Reenvio do mesmo passo (a página reenvia se não conseguir ler a resposta)
    var anterior = dados.leadId && cache.get(chave);
    if (anterior) return json(JSON.parse(anterior));

    var resposta = { ok: true };
    if (dados.etapa === "reuniao_agendada" && dados.reuniaoInicio) {
      var ev = criarReuniao(dados);
      dados.meetingLink = ev.link;
      dados.eventoId = ev.id;
      resposta.meetingLink = ev.link;
    }

    gravar(dados);
    if (dados.leadId) cache.put(chave, JSON.stringify(resposta), 21600);
    return json(resposta);
  } catch (err) {
    console.error(err);
    return json({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function criarReuniao(d) {
  var nome = [d.nome, d.sobrenome].filter(String).join(" ");
  var evento = {
    summary: "Apresentação B.Cashback · " + nome + (d.empresa ? " (" + d.empresa + ")" : ""),
    description: [
      "Reunião de apresentação ao vivo agendada pela landing page.",
      "",
      "Nome: " + nome,
      "Empresa: " + (d.empresa || ""),
      "WhatsApp: " + (d.whatsappFormatado || d.whatsapp || ""),
      "E-mail: " + (d.email || ""),
      "Segmento: " + (d.segmento || ""),
      "Cargo: " + (d.cargo || ""),
      "Faturamento: " + (d.faturamento || ""),
      "Lead: " + (d.leadId || "")
    ].join("\n"),
    start: { dateTime: d.reuniaoInicio },
    end: { dateTime: d.reuniaoFim || new Date(new Date(d.reuniaoInicio).getTime() + 30 * 60000).toISOString() },
    conferenceData: {
      createRequest: {
        requestId: (d.leadId || Utilities.getUuid()) + "-meet",
        conferenceSolutionKey: { type: "hangoutsMeet" }
      }
    },
    reminders: { useDefault: true }
  };
  if (CONVIDAR_LEAD && d.email) evento.attendees = [{ email: d.email, displayName: nome }];

  var criado = Calendar.Events.insert(evento, AGENDA_ID, {
    conferenceDataVersion: 1,
    sendUpdates: CONVIDAR_LEAD ? "all" : "none"
  });
  var link = criado.hangoutLink || "";
  if (!link && criado.conferenceData && criado.conferenceData.entryPoints) {
    criado.conferenceData.entryPoints.forEach(function (p) {
      if (!link && p.entryPointType === "video") link = p.uri;
    });
  }
  return { id: criado.id, link: link };
}

function gravar(dados) {
  var planilha = SpreadsheetApp.getActiveSpreadsheet();
  var aba = planilha.getSheetByName(ABA) || planilha.insertSheet(ABA);
  if (aba.getLastRow() === 0) {
    aba.appendRow(COLUNAS);
    aba.setFrozenRows(1);
  }
  // Usa a ordem do cabeçalho da planilha (permite colunas novas sem quebrar as antigas)
  var cab = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
  COLUNAS.forEach(function (c) {
    if (cab.indexOf(c) === -1) { cab.push(c); aba.getRange(1, cab.length).setValue(c); }
  });
  aba.appendRow(cab.map(function (c) {
    var v = dados[c] == null ? "" : String(dados[c]);
    return /^[=+\-@]/.test(v) ? "'" + v : v;  // evita que o Sheets trate como fórmula
  }));
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Rode pelo editor para autorizar e conferir: cria e apaga um evento de teste. */
function testarAgenda() {
  var ini = new Date(Date.now() + 24 * 3600 * 1000);
  var ev = criarReuniao({
    nome: "Teste", empresa: "B.Cashback", leadId: "TESTE-" + Date.now(),
    reuniaoInicio: ini.toISOString(), reuniaoFim: new Date(ini.getTime() + 30 * 60000).toISOString()
  });
  console.log("Link gerado: " + ev.link);
  Calendar.Events.remove(AGENDA_ID, ev.id);
}
