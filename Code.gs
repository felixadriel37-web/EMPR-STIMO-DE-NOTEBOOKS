// ===== Gestão de Notebooks — Google Apps Script =====
const SENHA_APP = "notebooksbiblioteca@123";
const TOTAL = 70;
const COLS = ["id","tipo","nome","curso","qtd","local","localOutro","de","ate","hIni","hFim","dias","obs","status","criado","atualizado","encerradoEm"];
const TZ = Session.getScriptTimeZone();

function aba_(nome, cab) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let a = ss.getSheetByName(nome);
  if (!a) {
    a = ss.insertSheet(nome);
    a.getRange("A:Z").setNumberFormat("@"); // texto puro: evita que datas/horas virem Date
    a.getRange(1, 1, 1, cab.length).setValues([cab]);
    a.setFrozenRows(1);
  }
  return a;
}
const agora_ = () => Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss");
const iso_ = d => Utilities.formatDate(d, TZ, "yyyy-MM-dd");
const resp_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function ler_(aba) {
  const v = aba.getDataRange().getValues(); v.shift();
  return v.filter(r => r[0] !== "").map(r => {
    const o = {}; COLS.forEach((c, i) => o[c] = String(r[i] === undefined ? "" : r[i]));
    o.qtd = Number(o.qtd); return o;
  });
}
function datas_(de, ate) {
  const r = [];
  for (const d = new Date(de + "T12:00:00"); iso_(d) <= ate && r.length < 800; d.setDate(d.getDate() + 1)) r.push([iso_(d), d.getDay()]);
  return r;
}
// Maior número de notebooks em uso ao mesmo tempo durante o período de n
function pico_(n, o) {
  let p = 0; const ds = String(n.dias).split(",");
  datas_(n.de, n.ate).forEach(([d, w]) => {
    if (!ds.includes("" + w)) return;
    const a = o.filter(x => x.de <= d && x.ate >= d && x.dias.split(",").includes("" + w) && x.hIni < n.hFim && n.hIni < x.hFim);
    [n.hIni, ...a.map(x => x.hIni)].filter(t => t >= n.hIni).forEach(t => {
      p = Math.max(p, a.filter(x => x.hIni <= t && t < x.hFim).reduce((s, x) => s + x.qtd, 0));
    });
  });
  return p;
}
function linhaDe_(aba, id) { return aba.getRange("A:A").getValues().findIndex(r => r[0] === id) + 1; }
function log_(id, acao, resumo) { aba_("LOG", ["data","id","acao","resumo"]).appendRow([agora_(), id, acao, resumo]); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // evita conflito se duas pessoas salvarem ao mesmo tempo
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === "login") {
      const ok = d.senha === SENHA_APP;
      return resp_({ sucesso: ok, mensagem: ok ? "Acesso liberado" : "Senha incorreta" });
    }
    if (d.senha !== SENHA_APP) return resp_({ sucesso: false, mensagem: "Não autorizado" });

    const aba = aba_("AGENDAMENTOS", COLS), lista = ler_(aba);

    if (d.action === "listar") return resp_({ sucesso: true, agendamentos: lista });

    if (d.action === "salvar") {
      const a = d.agendamento, ex = a.id ? lista.find(x => x.id === a.id) : null;
      if (a.id && !ex) return resp_({ sucesso: false, mensagem: "Agendamento não encontrado" });
      if (ex && ex.status === "ENCERRADO") return resp_({ sucesso: false, mensagem: "Este empréstimo já foi encerrado" });
      const livre = TOTAL - pico_(a, lista.filter(x => x.id !== a.id && x.status !== "ENCERRADO"));
      if (!(a.qtd >= 1) || a.qtd > livre) return resp_({ sucesso: false, mensagem: "Só há " + livre + " notebooks disponíveis neste período." });
      const n = ex ? Object.assign({}, ex) : { id: "nb-" + Date.now(), status: "ATIVO", criado: agora_(), encerradoEm: "" };
      ["tipo","nome","curso","qtd","local","localOutro","de","ate","hIni","hFim","dias","obs"].forEach(c => n[c] = a[c] === undefined ? "" : a[c]);
      n.atualizado = agora_();
      const vals = COLS.map(c => n[c]);
      if (ex) aba.getRange(linhaDe_(aba, ex.id), 1, 1, COLS.length).setValues([vals]); else aba.appendRow(vals);
      log_(n.id, ex ? "EDITADO" : "CRIADO", JSON.stringify(a));
      return resp_({ sucesso: true, id: n.id });
    }

    if (d.action === "encerrar") {
      const ex = lista.find(x => x.id === d.id);
      if (!ex) return resp_({ sucesso: false, mensagem: "Agendamento não encontrado" });
      const l = linhaDe_(aba, d.id);
      aba.getRange(l, COLS.indexOf("status") + 1).setValue("ENCERRADO");
      aba.getRange(l, COLS.indexOf("encerradoEm") + 1).setValue(agora_());
      log_(d.id, "ENCERRADO", "");
      return resp_({ sucesso: true });
    }
    return resp_({ sucesso: false, mensagem: "Ação inválida" });
  } catch (err) {
    return resp_({ sucesso: false, mensagem: err.toString() });
  } finally {
    lock.releaseLock();
  }
}
