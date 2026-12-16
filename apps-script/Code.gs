/**
 * @OnlyCurrentDoc
 *
 * Restringe o acesso do script à planilha à qual ele está vinculado
 * (escopo spreadsheets.currentonly), em vez de todas as planilhas do Drive.
 * O script só usa SpreadsheetApp.getActiveSpreadsheet(), nunca openById/openByUrl.
 */
// ═══════════════════════════════════════════════════════════
// CREDIX TIME TRACKING — Google Apps Script Backend
// ═══════════════════════════════════════════════════════════
// Abas usadas nesta planilha (criadas automaticamente quando necessário):
//   Records  — um registro por linha (batida de ponto ou ocorrência)
//   Users    — colaboradores, quem é admin, e os hashes de senha
//   Settings — legado: senha do admin antes de cada um ter a sua
//
// Os hashes NUNCA são devolvidos ao navegador. A conferência de senha
// acontece aqui dentro, na ação "login".
//
// Depois de editar este arquivo: Ctrl+S e
// Implantar › Gerenciar implantações › ✏️ › Versão: Nova versão › Implantar

const SHEET_NAME = "Records";
const RECORD_COLUMNS = ["id", "user", "name", "type", "date", "time", "notes", "timestamp"];
const USER_COLUMNS = ["key", "name", "admin", "pwdHash", "wordHash", "email"];

// Pedidos de correção de ponto. Ficam aqui e não em Records, para um pedido
// pendente não entrar em nenhum cálculo de horas antes de ser aprovado. Ao
// aprovar, é este backend que grava a batida em Records — e a linha do pedido
// permanece como histórico de quem pediu, por quê, e quem aprovou.
const REQUEST_COLUMNS = ["id", "user", "name", "action", "targetId", "type", "date",
                         "time", "reason", "doc", "status", "createdAt", "reviewedBy", "reviewedAt"];
const PUNCH_TYPES_BE = ["Clock In", "Lunch Out", "Lunch In", "Clock Out"];
const OCCURRENCE_TYPES_BE = ["Medical Leave", "Holiday", "Day Off", "Vacation"];
// Registro especial: não é folga nem batida — só diz que naquele dia não houve
// almoço, então a 1h automática não é descontada.
const NO_LUNCH_BE = "No Lunch";

// Login and the app's refresh ask for only this window, so the payload stays
// small as the Records sheet grows over the months. The full history is fetched
// on demand when someone opens an older period in the reports.
const RECENT_DAYS_BE = 75;

// Keeps records dated within the last `days`, plus anything in the future
// (planned vacations) and anything with an unreadable date (never silently drop).
function recentRecords_(records, days) {
  const c = new Date();
  c.setDate(c.getDate() - days);
  const cutoff = c.getFullYear() * 10000 + (c.getMonth() + 1) * 100 + c.getDate();
  return records.filter(function (r) {
    const k = dateKeyBE_(brDateBE_(r.date));
    return k === 0 || k >= cutoff;
  });
}

// Uma ocorrência de dia inteiro é neutra no saldo e é registrada direto. Uma com
// janela de horário justifica a ausência (não credita horas) e passa por
// aprovação, como uma correção de batida.
function parseWindowBE_(time) {
  const m = String(time || "").match(/^(\d{1,2}:\d{2}(?::\d{2})?)\s*-\s*(\d{1,2}:\d{2}(?::\d{2})?)$/);
  if (!m) return null;
  const secs = function (t) {
    const p = String(t).split(":");
    return (parseInt(p[0], 10) || 0) * 3600 + (parseInt(p[1], 10) || 0) * 60 + (parseInt(p[2], 10) || 0);
  };
  return secs(m[2]) > secs(m[1]) ? { from: m[1], to: m[2] } : null;
}

const DEFAULT_USERS = [
  { key: "evelyn", name: "Evelyn", admin: false, pwdHash: "", wordHash: "" },
  { key: "patrick", name: "Patrick", admin: false, pwdHash: "", wordHash: "" },
  { key: "elisangela", name: "Elisangela", admin: false, pwdHash: "", wordHash: "" },
  { key: "enzo", name: "Enzo", admin: true, pwdHash: "", wordHash: "" }
];

function doGet(e) { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

// Só as gravações precisam da fila. Antes tudo esperava, e uma leitura durante
// uma gravação de outra pessoa ficava parada sem motivo.
const WRITE_ACTIONS = ["addRecord", "updateRecord", "deleteRecord", "saveUsers",
                       "setPassword", "setSecurityWord", "resetPassword",
                       "createRequest", "reviewRequest"];

function handleRequest(e) {
  const params = (e && e.parameter) || {};
  let body;
  try {
    body = (e && e.postData && e.postData.contents) ? JSON.parse(e.postData.contents) : {};
  } catch (err) {
    return json_({ success: false, error: "Malformed request body" });
  }
  const action = params.action || body.action || null;

  let lock = null;
  if (WRITE_ACTIONS.indexOf(action) > -1) {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) {
      return json_({ success: false, error: "Planilha ocupada, tente novamente." });
    }
  }

  try {

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // Opening the Records sheet costs a read, and half the actions never touch
    // it — getUsers, called on every page load, among them. Open it on demand.
    let recordSheet = null;
    const sheet = function () {
      if (!recordSheet) recordSheet = getRecordSheet_(ss);
      return recordSheet;
    };

    // ── REGISTROS ──────────────────────────────────────────
    // Ler exige senha válida. A página é pública e o endereço do backend está
    // no código-fonte dela, então sem isso qualquer um com o link leria a
    // jornada de trabalho de todo mundo.
    if (action === "getRecords") {
      if (!authUser_(readUsers_(ss), body)) {
        return json_({ success: false, authRequired: true, error: "Sign in required to read the records." });
      }
      // The app asks for just the recent window to keep login/refresh light as the
      // sheet grows; it fetches the whole history only when an old period is opened.
      const all = readRecords_(sheet());
      return json_({ success: true, records: body.recent ? recentRecords_(all, RECENT_DAYS_BE) : all });
    }

    // Gravar também exige senha: cada um grava só o próprio ponto, e só um
    // admin grava em nome de outra pessoa, corrige ou apaga.
    if (action === "addRecord") {
      const rec = body.record || {};
      if (!rec.id) return json_({ success: false, error: "Record without id" });
      const who = authUser_(readUsers_(ss), body);
      if (!who) return json_({ success: false, authRequired: true, error: "Sign in again to save." });
      if (!who.admin && String(rec.user) !== who.key) {
        return json_({ success: false, error: "You can only record your own time." });
      }
      sheet().appendRow(recordToRow_(rec));
      return json_({ success: true });
    }

    if ((action === "updateRecord" || action === "deleteRecord") && !adminAuth_(readUsers_(ss), body)) {
      return json_({ success: false, authRequired: true, error: "Admin password required." });
    }

    if (action === "updateRecord") {
      const rec = body.record || {};
      const rowIndex = findRowById_(sheet(), rec.id);
      if (rowIndex === -1) return json_({ success: false, error: "Record not found" });
      sheet().getRange(rowIndex, 1, 1, RECORD_COLUMNS.length).setValues([recordToRow_(rec)]);
      return json_({ success: true });
    }

    if (action === "deleteRecord") {
      const rowIndex = findRowById_(sheet(), body.id);
      if (rowIndex === -1) return json_({ success: false, error: "Record not found" });
      sheet().deleteRow(rowIndex);
      return json_({ success: true });
    }

    // ── PEDIDOS DE CORREÇÃO ────────────────────────────────
    if (action === "getRequests") {
      const me = authUser_(readUsers_(ss), body);
      if (!me) return json_({ success: false, authRequired: true, error: "Sign in required." });
      const all = readRequests_(ss);
      // cada um vê os seus; o admin vê todos, porque é quem aprova
      return json_({ success: true, requests: me.admin ? all : all.filter(r => r.user === me.key) });
    }

    if (action === "createRequest") {
      const me = authUser_(readUsers_(ss), body);
      if (!me) return json_({ success: false, authRequired: true, error: "Sign in required." });

      const req = body.request || {};
      // ninguém pede correção no nome de outra pessoa
      if (String(req.user || "") !== me.key) {
        return json_({ success: false, error: "You can only request corrections for yourself." });
      }
      const isNoLunch = String(req.action || "") === "nolunch";
      if (!req.id || !req.date || (!req.time && !isNoLunch)) {
        return json_({ success: false, error: "Date and time are required." });
      }
      if (!String(req.reason || "").trim()) {
        return json_({ success: false, error: "A reason is required." });
      }

      const isOccurrence = String(req.action || "") === "occurrence";
      let targetId = "";

      if (isNoLunch) {
        // "Não almocei": aprovado, grava um registro No Lunch e aquele dia deixa
        // de ter a 1h de almoço descontada. Um por dia.
        const date = String(req.date);
        const already = readRecords_(sheet()).some(function (r) {
          return String(r.user) === me.key && brDateBE_(r.date) === date && r.type === NO_LUNCH_BE;
        });
        const pending = readRequests_(ss).some(function (r) {
          return r.user === me.key && r.date === date && r.action === "nolunch" && r.status === "pending";
        });
        if (already || pending) {
          return json_({ success: false, error: "There is already a no-lunch " + (already ? "record" : "request") + " for " + date + "." });
        }
        appendRequest_(ss, {
          id: String(req.id), user: me.key, name: me.name, action: "nolunch", targetId: "",
          type: NO_LUNCH_BE, date: date, time: "",
          reason: String(req.reason).trim(), doc: "", status: "pending",
          createdAt: String(req.createdAt || ""), reviewedBy: "", reviewedAt: ""
        });
        return json_({ success: true });
      }

      if (isOccurrence) {
        if (OCCURRENCE_TYPES_BE.indexOf(String(req.type)) === -1) {
          return json_({ success: false, error: "Invalid occurrence type." });
        }
        // só a de janela passa por aqui: a de dia inteiro é neutra e vai direto
        if (!parseWindowBE_(req.time)) {
          return json_({ success: false, error: "An occurrence request needs a valid time window." });
        }
      } else {
        if (PUNCH_TYPES_BE.indexOf(String(req.type)) === -1) {
          return json_({ success: false, error: "Invalid punch type." });
        }
        targetId = String(req.targetId || "");
        if (targetId) {
          // só faz sentido alterar uma batida que existe e é da própria pessoa
          const target = findRecordById_(sheet(), targetId);
          if (!target) return json_({ success: false, error: "The punch to change no longer exists." });
          if (String(target.user) !== me.key) {
            return json_({ success: false, error: "That punch belongs to someone else." });
          }
        }
      }

      appendRequest_(ss, {
        id: String(req.id), user: me.key, name: me.name,
        action: isOccurrence ? "occurrence" : (targetId ? "edit" : "add"),
        targetId: targetId,
        type: String(req.type), date: String(req.date), time: String(req.time),
        reason: String(req.reason).trim(), doc: String(req.doc || "").trim(),
        status: "pending",
        createdAt: String(req.createdAt || ""), reviewedBy: "", reviewedAt: ""
      });
      return json_({ success: true });
    }

    if (action === "reviewRequest") {
      const users = readUsers_(ss);
      if (!isAdminProof_(users, body)) {
        return json_({ success: false, error: "Admin password required." });
      }
      const decision = String(body.decision || "");
      if (decision !== "approve" && decision !== "reject") {
        return json_({ success: false, error: "Decision must be approve or reject." });
      }

      const requests = readRequests_(ss);
      const req = pickRequest_(requests, body.id);
      if (!req) return json_({ success: false, error: "Request not found." });
      if (req.status !== "pending") {
        return json_({ success: false, error: "This request was already " + req.status + "." });
      }

      if (decision === "approve") {
        if (req.action === "edit") {
          const rowIndex = findRowById_(sheet(), req.targetId);
          if (rowIndex === -1) {
            return json_({ success: false, error: "The punch to change no longer exists." });
          }
          const current = findRecordById_(sheet(), req.targetId);
          sheet().getRange(rowIndex, 1, 1, RECORD_COLUMNS.length).setValues([recordToRow_({
            id: current.id, user: current.user, name: current.name,
            type: req.type, date: req.date, time: req.time,
            // A justificativa tem de ficar na própria batida, igual acontece
            // quando o pedido é de adição. Antes ela só ficava na aba Requests,
            // então uma alteração aprovada aparecia sem explicação em todo lugar
            // onde a batida é mostrada — enquanto uma adição aparecia com ela.
            notes: withReason_(current.notes, req.reason),
            timestamp: current.timestamp
          })]);
        } else if (req.action === "nolunch") {
          sheet().appendRow(recordToRow_({
            id: req.id, user: req.user, name: req.name,
            type: NO_LUNCH_BE, date: req.date, time: "",
            notes: withReason_("", req.reason),
            timestamp: String(body.reviewedAt || req.createdAt || "")
          }));
        } else if (req.action === "occurrence") {
          // Igual ao que uma ocorrência registrada direto grava: o link do
          // documento e a justificativa, na mesma ordem.
          sheet().appendRow(recordToRow_({
            id: req.id, user: req.user, name: req.name,
            type: req.type, date: req.date, time: req.time,
            notes: [req.doc, req.reason].filter(function (v) { return !!v; }).join(" "),
            timestamp: String(body.reviewedAt || req.createdAt || "")
          }));
        } else {
          sheet().appendRow(recordToRow_({
            id: req.id, user: req.user, name: req.name,
            type: req.type, date: req.date, time: req.time,
            notes: withReason_("", req.reason),
            timestamp: String(body.reviewedAt || req.createdAt || "")
          }));
        }
      }

      req.status = decision === "approve" ? "approved" : "rejected";
      req.reviewedBy = String(body.adminKey || "");
      req.reviewedAt = String(body.reviewedAt || "");
      writeRequests_(ss, requests);
      return json_({ success: true });
    }

    // ── COLABORADORES ──────────────────────────────────────
    // Devolve só o que a tela precisa. Os hashes não saem daqui.
    if (action === "getUsers") {
      const users = readUsers_(ss).map(function (u) {
        return {
          key: u.key,
          name: u.name,
          admin: u.admin,
          hasPassword: !!u.pwdHash,
          hasWord: !!u.wordHash
        };
      });
      return json_({ success: true, users: users });
    }

    if (action === "saveUsers") {
      const incoming = body.users;
      if (!Array.isArray(incoming) || !incoming.length) {
        return json_({ success: false, error: "Empty user list refused" });
      }
      // Só um admin muda a lista — senão qualquer um com o endereço se
      // cadastraria como admin.
      const current = readUsers_(ss);
      const caller = adminAuth_(current, body);
      if (!caller) return json_({ success: false, authRequired: true, error: "Admin password required." });
      // preserva as senhas de quem continua na lista
      const byKey = {};
      current.forEach(function (u) { byKey[u.key] = u; });
      const merged = incoming.map(function (u) {
        const key = String(u.key).trim();
        const old = byKey[key] || {};
        return {
          key: key,
          name: String(u.name).trim(),
          admin: u.admin === true,
          pwdHash: old.pwdHash || "",
          wordHash: old.wordHash || "",
          email: old.email || ""
        };
      });
      // Ninguém tira o próprio acesso de admin: assim o time nunca fica sem admin.
      const self = pickUser_(merged, caller.key);
      if (!self || !self.admin) {
        return json_({ success: false, error: "You can't remove your own admin access." });
      }
      writeUsers_(ss, merged);
      return json_({ success: true });
    }

    // ── AUTENTICAÇÃO ───────────────────────────────────────
    if (action === "login") {
      const user = findUser_(ss, body.user);
      if (!user) return json_({ success: false, error: "This collaborator no longer exists." });
      if (!user.pwdHash) {
        // primeiro acesso: a tela pede para criar a senha
        return json_({ success: false, needsPassword: true, error: "No password set yet." });
      }
      if (String(body.pwdHash || "") !== user.pwdHash) {
        return json_({ success: false, error: "Incorrect password." });
      }
      // Os registros vão junto: a sessão acabou de ser autenticada, então isso
      // poupa uma ida ao servidor logo depois — e cada ida custa ~1-2 segundos.
      // Só a janela recente, para o login ser leve mesmo com a planilha grande; o
      // app busca o histórico completo só quando abre um período antigo.
      const requests = readRequests_(ss);
      return json_({
        success: true,
        user: { key: user.key, name: user.name, admin: user.admin, hasWord: !!user.wordHash },
        records: recentRecords_(readRecords_(sheet()), RECENT_DAYS_BE),
        requests: user.admin ? requests : requests.filter(r => r.user === user.key)
      });
    }

    // Troca de senha. Precisa de uma prova, conferida aqui no servidor:
    // a senha atual, a palavra de segurança, ou a senha de um admin.
    if (action === "setPassword") {
      const users = readUsers_(ss);
      const user = pickUser_(users, body.user);
      if (!user) return json_({ success: false, error: "This collaborator no longer exists." });
      const newHash = String(body.pwdHash || "");
      if (!newHash) return json_({ success: false, error: "Missing new password." });

      const allowed = authorize_(users, user, body);
      if (allowed !== true) return json_({ success: false, error: allowed });

      user.pwdHash = newHash;
      if (body.wordHash && !user.wordHash) user.wordHash = String(body.wordHash);
      writeUsers_(ss, users);
      return json_({ success: true });
    }

    if (action === "setSecurityWord") {
      const users = readUsers_(ss);
      const user = pickUser_(users, body.user);
      if (!user) return json_({ success: false, error: "This collaborator no longer exists." });
      const newWord = String(body.wordHash || "");
      if (!newWord) return json_({ success: false, error: "Missing security word." });

      const allowed = authorize_(users, user, body);
      if (allowed !== true) return json_({ success: false, error: allowed });

      user.wordHash = newWord;
      writeUsers_(ss, users);
      return json_({ success: true });
    }

    // Admin zera a senha de alguém — a pessoa cria uma nova no próximo acesso.
    if (action === "resetPassword") {
      const users = readUsers_(ss);
      const user = pickUser_(users, body.user);
      if (!user) return json_({ success: false, error: "This collaborator no longer exists." });
      if (!isAdminProof_(users, body)) {
        return json_({ success: false, error: "Admin password required." });
      }
      // Zera a palavra de segurança também: quem pede reset normalmente esqueceu
      // as duas, e a palavra nova escolhida no primeiro acesso só é gravada
      // quando não existe uma — com a antiga lá, ela seria ignorada.
      user.pwdHash = "";
      user.wordHash = "";
      writeUsers_(ss, users);
      return json_({ success: true });
    }

    // getSettings/saveSettings foram removidos de propósito. Eram a senha única
    // do admin; uma aba com o código antigo em cache liria "nenhuma senha" e
    // voltaria a aceitar a senha padrão. Sem a ação, aquela aba falha e usa o
    // próprio armazenamento local, sem abrir brecha.
    return json_({ success: false, error: "Unknown action" });

  } catch (err) {
    return json_({ success: false, error: err.toString() });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// ═══════════════════════════════════════════════════════════
// AUTORIZAÇÃO
// ═══════════════════════════════════════════════════════════
// Devolve true, ou a mensagem do motivo da recusa.
function authorize_(users, user, body) {
  // primeiro acesso: ninguém definiu senha ainda
  if (!user.pwdHash) return true;
  if (body.currentPwdHash && String(body.currentPwdHash) === user.pwdHash) return true;
  if (body.wordHash && user.wordHash && String(body.wordHash) === user.wordHash) return true;
  if (isAdminProof_(users, body)) return true;
  return "Current password, security word or admin password required.";
}

// Anexa a justificativa da correção ao que a batida já tinha — um link do Drive
// ou uma observação não podem ser perdidos para dar lugar a ela.
function withReason_(existing, reason) {
  const note = "Correction — " + String(reason == null ? "" : reason).trim();
  const before = String(existing == null ? "" : existing).trim();
  return before ? before + " · " + note : note;
}

// Quem é a pessoa da requisição, conferindo a senha aqui no servidor.
// Devolve o usuário, ou null se a senha não bate.
function authUser_(users, body) {
  const user = pickUser_(users, body.user);
  if (!user || !user.pwdHash) return null;
  return String(body.pwdHash || "") === user.pwdHash ? user : null;
}

function isAdminProof_(users, body) {
  if (!body.adminKey || !body.adminPwdHash) return false;
  const admin = pickUser_(users, body.adminKey);
  if (!admin || !admin.admin || !admin.pwdHash) return false;
  return String(body.adminPwdHash) === admin.pwdHash;
}

// Um admin logado — pela senha da própria sessão (user/pwdHash) ou pela prova
// de admin (adminKey/adminPwdHash). Devolve o admin, ou null.
function adminAuth_(users, body) {
  const who = authUser_(users, body);
  if (who && who.admin) return who;
  return isAdminProof_(users, body) ? pickUser_(users, body.adminKey) : null;
}

function pickUser_(users, key) {
  const wanted = String(key || "").trim();
  if (!wanted) return null;
  for (let i = 0; i < users.length; i++) {
    if (users[i].key === wanted) return users[i];
  }
  return null;
}

function findUser_(ss, key) {
  return pickUser_(readUsers_(ss), key);
}

// ═══════════════════════════════════════════════════════════
// HELPERS
// ═══════════════════════════════════════════════════════════
function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── PEDIDOS ────────────────────────────────────────────────
function getRequestSheet_(ss) {
  let sh = ss.getSheetByName("Requests");
  if (!sh) {
    sh = ss.insertSheet("Requests");
    sh.appendRow(REQUEST_COLUMNS);
    sh.setFrozenRows(1);
    requestHeaderChecked = true;
    return sh;
  }
  return healRequestHeader_(sh);
}

// A aba Requests nasceu sem a coluna `doc`. Ler é por nome de coluna, então o
// cabeçalho antigo seria lido sem problema — mas gravar é por posição, e aí o
// `doc` cairia na coluna do `status`: o pedido novo entraria sem status e nunca
// apareceria como pendente para o admin. Então o cabeçalho é acertado antes,
// remontando as linhas que já existem pelo nome da coluna delas.
//
// Confere o cabeçalho, não a planilha toda, e só uma vez por execução.
let requestHeaderChecked = false;

function healRequestHeader_(sh) {
  if (requestHeaderChecked) return sh;
  requestHeaderChecked = true;

  const header = sh.getRange(1, 1, 1, REQUEST_COLUMNS.length).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  if (header.join("|") === REQUEST_COLUMNS.join("|")) return sh;

  const rows = sh.getDataRange().getValues();
  const old = rows.length ? rows[0].map(function (h) { return String(h).trim(); }) : [];
  const body = rows.slice(1).filter(function (row) { return String(row[0]).trim() !== ""; });
  const rebuilt = body.map(function (row) {
    return REQUEST_COLUMNS.map(function (name) {
      const i = old.indexOf(name);
      return asText_(i > -1 && i < row.length ? String(row[i] || "").trim() : "");
    });
  });

  sh.clear();
  sh.appendRow(REQUEST_COLUMNS);
  rebuilt.forEach(function (row) { sh.appendRow(row); });
  sh.setFrozenRows(1);
  Logger.log("Requests: cabeçalho atualizado, " + rebuilt.length + " pedido(s) remontado(s)");
  return sh;
}

function readRequests_(ss) {
  const sh = getRequestSheet_(ss);
  const rows = sh.getDataRange().getValues();
  const header = rows.length ? rows[0].map(h => String(h).trim()) : [];
  return rows.slice(1)
    .filter(function (row) { return String(row[0]).trim() !== ""; })
    .map(function (row) {
      const obj = {};
      REQUEST_COLUMNS.forEach(function (name) {
        const i = header.indexOf(name);
        obj[name] = i > -1 && i < row.length ? String(row[i] || "").trim() : "";
      });
      return obj;
    });
}

function requestToRow_(req) {
  return REQUEST_COLUMNS.map(function (name) { return asText_(req[name] || ""); });
}

function appendRequest_(ss, req) {
  getRequestSheet_(ss).appendRow(requestToRow_(req));
}

function writeRequests_(ss, requests) {
  const sh = getRequestSheet_(ss);
  sh.clear();
  sh.appendRow(REQUEST_COLUMNS);
  requests.forEach(function (r) { sh.appendRow(requestToRow_(r)); });
  sh.setFrozenRows(1);
}

function pickRequest_(requests, id) {
  const wanted = String(id || "").trim();
  if (!wanted) return null;
  for (let i = 0; i < requests.length; i++) {
    if (requests[i].id === wanted) return requests[i];
  }
  return null;
}

function findRecordById_(sheet, id) {
  const wanted = String(id || "").trim();
  if (!wanted) return null;
  const data = sheet.getDataRange().getValues();
  const header = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === wanted) {
      const obj = {};
      header.forEach(function (h, j) { obj[String(h).trim()] = data[i][j]; });
      return obj;
    }
  }
  return null;
}

function readRecords_(sheet) {
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];
  return data.slice(1)
    .filter(function (row) { return String(row[0]).trim() !== ""; })
    .map(function (row) {
      const obj = {};
      headerRow.forEach(function (h, i) { obj[h] = row[i]; });
      return obj;
    });
}

function getRecordSheet_(ss) {
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(RECORD_COLUMNS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// O apóstrofo força a célula a ficar como texto. Sem isso o Sheets converte
// "11/08/2026" conforme o idioma da planilha e "20:42:07" virava um horário
// serial (1899-12-30T...), que era o que chegava torto no app.
function asText_(value) {
  const s = (value === null || value === undefined) ? "" : String(value);
  return s === "" ? "" : "'" + s;
}

function recordToRow_(rec) {
  return [
    asText_(rec.id),
    asText_(rec.user),
    asText_(rec.name),
    asText_(rec.type),
    asText_(rec.date),
    asText_(rec.time),
    asText_(rec.notes || ""),
    asText_(rec.timestamp)
  ];
}

// devolve o número da linha na planilha (1-based) ou -1
function findRowById_(sheet, id) {
  const wanted = String(id || "").trim();
  if (!wanted) return -1;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === wanted) return i + 1;
  }
  return -1;
}

const TRUTHY = ["true", "verdadeiro", "sim", "yes", "1", "x"];

function readUsers_(ss) {
  const sh = ss.getSheetByName("Users");
  if (!sh) return migrateLegacySecret_(ss, DEFAULT_USERS.map(cloneUser_));

  const rows = sh.getDataRange().getValues();
  const header = rows.length ? rows[0].map(function (h) { return String(h).trim(); }) : [];
  const col = {};
  USER_COLUMNS.forEach(function (name) { col[name] = header.indexOf(name); });

  const users = rows.slice(1)
    .filter(function (row) { return String(row[0]).trim() !== ""; })
    .map(function (row) {
      const pick = function (name, fallbackIndex) {
        const i = col[name] > -1 ? col[name] : fallbackIndex;
        return i > -1 && i < row.length ? row[i] : "";
      };
      return {
        key: String(pick("key", 0)).trim(),
        name: String(pick("name", 1) || pick("key", 0)).trim(),
        admin: TRUTHY.indexOf(String(pick("admin", 2)).trim().toLowerCase()) > -1,
        pwdHash: String(pick("pwdHash", 3) || "").trim(),
        wordHash: String(pick("wordHash", 4) || "").trim(),
        // Only used server-side (the monthly report). Never returned by getUsers.
        email: String(pick("email", -1) || "").trim()
      };
    });

  if (!users.length) return migrateLegacySecret_(ss, DEFAULT_USERS.map(cloneUser_));
  return migrateLegacySecret_(ss, users);
}

function cloneUser_(u) {
  return { key: u.key, name: u.name, admin: u.admin, pwdHash: u.pwdHash || "", wordHash: u.wordHash || "", email: u.email || "" };
}

// A senha do admin morava na aba Settings, quando era uma só para todos.
// Na primeira leitura ela passa para o primeiro admin sem senha própria, e a
// aba Settings é esvaziada — senão, com dois admins, o segundo herdaria a mesma
// senha na leitura seguinte.
function migrateLegacySecret_(ss, users) {
  // This runs once in the life of the spreadsheet, but it was reading the
  // Settings sheet on every single request that looked at a user — a wasted
  // read on every login. A script property answers in microseconds.
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("legacyMigrated") === "1") return users;

  const legacy = readSettings_(ss);
  if (!legacy.pwdHash) {
    props.setProperty("legacyMigrated", "1");
    return users;
  }

  let target = null;
  for (let i = 0; i < users.length; i++) {
    if (users[i].admin && !users[i].pwdHash) { target = users[i]; break; }
  }
  if (target) {
    target.pwdHash = legacy.pwdHash;
    if (!target.wordHash && legacy.wordHash) target.wordHash = legacy.wordHash;
    writeUsers_(ss, users);
  }
  clearLegacySecret_(ss);
  props.setProperty("legacyMigrated", "1");
  return users;
}

function clearLegacySecret_(ss) {
  const sh = ss.getSheetByName("Settings");
  if (!sh) return;
  sh.clear();
  sh.appendRow(["key", "value"]);
  sh.appendRow(["migrated", "os hashes agora ficam na aba Users, um por pessoa"]);
}

function writeUsers_(ss, users) {
  let sh = ss.getSheetByName("Users");
  if (!sh) sh = ss.insertSheet("Users");
  sh.clear();
  sh.appendRow(USER_COLUMNS);
  users.forEach(function (u) {
    sh.appendRow([
      asText_(u.key),
      asText_(u.name),
      u.admin === true,
      asText_(u.pwdHash || ""),
      asText_(u.wordHash || ""),
      asText_(u.email || "")
    ]);
  });
  sh.setFrozenRows(1);
}

function readSettings_(ss) {
  const out = { pwdHash: "", wordHash: "" };
  const sh = ss.getSheetByName("Settings");
  if (!sh) return out;
  sh.getDataRange().getValues().slice(1).forEach(function (row) {
    if (row[0]) out[String(row[0]).trim()] = String(row[1] || "").trim();
  });
  return out;
}

// Roda esta função no editor (▶ Run) para descobrir a planilha ligada ao script.
function qualPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Nome: " + ss.getName());
  Logger.log("Link: " + ss.getUrl());
}

// ═══════════════════════════════════════════════════════════
// RELATÓRIO MENSAL POR E-MAIL
// ═══════════════════════════════════════════════════════════
// Todo mês manda, para cada colaborador com e-mail na aba Users, um CSV com as
// batidas e o banco de horas do mês que acabou. Roda por um gatilho de tempo —
// não depende do app aberto. O cálculo do saldo reproduz o do app: meta 8h (8h48 antes de 07/12/2026),
// 1h de almoço descontada quando não foi batida, ocorrência com janela só
// justifica (não credita horas), dia com número ímpar de batidas não entra no saldo, feriado
// não tem meta (hora trabalhada nele é extra).
// Meta mudou em 07/12/2026 (40h semanais, 9h–12h e 13h–18h): 8h por dia dali
// em diante; antes, 8h48 (44h). Manter igual ao index.html.
const TARGET_CHANGE_KEY_BE = 20261207;
const TARGET_BEFORE_SECONDS_BE = 8 * 3600 + 48 * 60;
const DAILY_TARGET_SECONDS_BE = 8 * 3600;
function dailyTargetForBE_(brDate) {
  const k = dateKeyBE_(brDate);
  return k && k < TARGET_CHANGE_KEY_BE ? TARGET_BEFORE_SECONDS_BE : DAILY_TARGET_SECONDS_BE;
}
const LUNCH_SECONDS_BE = 3600;

function timeKeyBE_(t) {
  const p = String(t || "").split(":");
  return (parseInt(p[0], 10) || 0) * 3600 + (parseInt(p[1], 10) || 0) * 60 + (parseInt(p[2], 10) || 0);
}
function dateKeyBE_(d) {
  const p = String(d || "").split("/");   // DD/MM/YYYY
  return p.length === 3 ? parseInt(p[2], 10) * 10000 + parseInt(p[1], 10) * 100 + parseInt(p[0], 10) : 0;
}
function isPunchTypeBE_(type) { return PUNCH_TYPES_BE.indexOf(String(type)) > -1; }

// A célula pode voltar como Date se algum dia foi digitado direto na planilha,
// em vez de gravado como texto pelo app. Normaliza para o formato do app.
function brDateBE_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "dd/MM/yyyy");
  return String(v == null ? "" : v).trim();
}
function hmsBE_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "HH:mm:ss");
  return String(v == null ? "" : v).trim();
}

function workedSecondsBE_(punches) {
  const sorted = punches.slice().sort(function (a, b) { return timeKeyBE_(a.time) - timeKeyBE_(b.time); });
  let total = 0, openAt = null;
  sorted.forEach(function (r) {
    const t = timeKeyBE_(r.time);
    if (r.type === "Clock In" || r.type === "Lunch In") { if (openAt === null) openAt = t; }
    else if (openAt !== null) { total += Math.max(0, t - openAt); openAt = null; }
  });
  return total;
}
function lunchOffBE_(punches) {
  const punched = punches.some(function (r) { return r.type === "Lunch Out" || r.type === "Lunch In"; });
  if (punched) return 0;
  return workedSecondsBE_(punches) > 0 ? LUNCH_SECONDS_BE : 0;
}
function windowSecondsBE_(time) {
  const w = parseWindowBE_(time);
  return w ? (timeKeyBE_(w.to) - timeKeyBE_(w.from)) : 0;
}
function formatDurationBE_(s) {
  const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60);
  return h + "h " + (m < 10 ? "0" + m : m) + "m";
}
function formatSignedBE_(s) { return (s < 0 ? "-" : "+") + formatDurationBE_(Math.abs(s)); }

// ── Feriados ──────────────────────────────────────────────
// Nacionais + cidade/estado de São Paulo, aplicados sozinhos: dia de feriado
// não tem meta (não gera débito) e hora trabalhada nele é extra. Corpus Christi,
// Carnaval e Quarta de Cinzas ficam de fora de propósito. Manter igual ao
// FIXED_HOLIDAYS do index.html.
const FIXED_HOLIDAYS_BE = {
  "01/01": "Confraternização Universal",
  "25/01": "Aniversário de São Paulo",
  "21/04": "Tiradentes",
  "01/05": "Dia do Trabalho",
  "09/07": "Revolução Constitucionalista",
  "07/09": "Independência do Brasil",
  "12/10": "Nossa Senhora Aparecida",
  "02/11": "Finados",
  "15/11": "Proclamação da República",
  "20/11": "Consciência Negra",
  "25/12": "Natal"
};

function easterDateBE_(y) {
  const a = y % 19, b = Math.floor(y / 100), c = y % 100;
  const d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31);
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(y, month - 1, day);
}

// { "DD/MM/YYYY": nome } de um ano.
function holidaysOfBE_(year) {
  const map = {};
  Object.keys(FIXED_HOLIDAYS_BE).forEach(function (k) { map[k + "/" + year] = FIXED_HOLIDAYS_BE[k]; });
  const gf = easterDateBE_(year); gf.setDate(gf.getDate() - 2);
  const p = function (n) { return n < 10 ? "0" + n : String(n); };
  map[p(gf.getDate()) + "/" + p(gf.getMonth() + 1) + "/" + year] = "Sexta-feira Santa";
  return map;
}

function holidayNameBE_(brDate) {
  const p = String(brDate || "").split("/");
  if (p.length !== 3) return "";
  return holidaysOfBE_(parseInt(p[2], 10))[brDate] || "";
}

// period opcional ({month, year}): acrescenta uma linha "Holiday" para cada
// feriado em dia útil do mês que não tem registro, só para aparecer no CSV.
function summariseUserDaysBE_(records, period) {
  const byDate = {};
  records.forEach(function (r) {
    const d = byDate[r.date] || (byDate[r.date] = { punches: [], occurrences: [], noLunch: false });
    if (r.type === NO_LUNCH_BE) d.noLunch = true;
    else (isPunchTypeBE_(r.type) ? d.punches : d.occurrences).push(r);
  });
  const days = Object.keys(byDate).map(function (date) {
    const day = byDate[date];
    const punches = day.punches;
    const first = function (t) { for (var i = 0; i < punches.length; i++) if (punches[i].type === t) return punches[i].time; return ""; };
    const last = function (t) { var v = ""; punches.forEach(function (p) { if (p.type === t) v = p.time; }); return v; };
    const lunch = day.noLunch ? 0 : lunchOffBE_(punches);   // "não almocei" aprovado
    const worked = Math.max(0, workedSecondsBE_(punches) - lunch);
    const justified = day.occurrences.reduce(function (s, o) { return s + windowSecondsBE_(o.time); }, 0);
    const fullDayOff = day.occurrences.some(function (o) { return !parseWindowBE_(o.time); });
    const incomplete = punches.length > 0 && punches.length % 2 === 1;
    const counts = !fullDayOff && !incomplete && (punches.length > 0 || justified > 0);
    const holiday = holidayNameBE_(date);
    const target = counts && !holiday ? dailyTargetForBE_(date) : 0;   // feriado: tudo é extra
    return {
      date: date, clockIn: first("Clock In"), clockOut: last("Clock Out"),
      lunchOut: first("Lunch Out"), lunchIn: first("Lunch In"), lunch: lunch, noLunch: day.noLunch,
      worked: worked, justified: justified, punchCount: punches.length,
      counts: counts, incomplete: incomplete, fullDayOff: fullDayOff, occurrences: day.occurrences,
      holiday: holiday, target: target,
      // horas justificadas não creditam: o dia mostra a falta, marcada como justificada
      balance: counts ? (worked - target) : 0
    };
  });

  if (period) {
    const map = holidaysOfBE_(period.year);
    Object.keys(map).forEach(function (br) {
      const p = br.split("/");
      if (parseInt(p[1], 10) !== period.month || byDate[br]) return;
      const wd = new Date(parseInt(p[2], 10), parseInt(p[1], 10) - 1, parseInt(p[0], 10)).getDay();
      if (wd === 0 || wd === 6) return;
      days.push({ date: br, clockIn: "", clockOut: "", lunchOut: "", lunchIn: "", lunch: 0,
        worked: 0, justified: 0, punchCount: 0, counts: false, incomplete: false,
        fullDayOff: false, occurrences: [], holiday: map[br], target: 0, balance: 0 });
    });
  }
  return days.sort(function (a, b) { return dateKeyBE_(a.date) - dateKeyBE_(b.date); });
}

function csvCellBE_(v) { return '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"'; }

function buildUserCsvBE_(name, days) {
  const lines = ["Collaborator,Date,Clock In,Lunch,Clock Out,Worked,Justified,Target,Balance,Note"];
  days.forEach(function (d) {
    const lunch = (d.lunchOut || d.lunchIn) ? [d.lunchOut, d.lunchIn].filter(Boolean).join(" - ")
      : d.noLunch ? "No lunch"
      : (d.lunch ? "-" + formatDurationBE_(d.lunch) : "");
    const occNote = d.occurrences.map(function (o) {
      const w = parseWindowBE_(o.time);
      const n = String(o.notes || "").trim();
      return o.type + (w ? " " + w.from + "-" + w.to : " (full day)") + (n ? " — " + n : "");
    }).join(" / ");
    const note = d.incomplete ? "uneven punches (" + d.punchCount + ")"
      : d.occurrences.length ? occNote
      : d.holiday ? "Holiday — " + d.holiday + (d.punchCount ? " (worked hours count as extra)" : "")
      : "";
    lines.push([name, d.date, d.clockIn, lunch, d.clockOut,
      d.punchCount ? formatDurationBE_(d.worked) : "",
      d.justified ? formatDurationBE_(d.justified) : "",
      d.counts ? formatDurationBE_(d.target) : "",
      d.counts ? formatSignedBE_(d.balance) : "",
      note].map(csvCellBE_).join(","));
  });
  const counted = days.filter(function (d) { return d.counts; });
  const worked = counted.reduce(function (s, d) { return s + d.worked; }, 0);
  const justified = counted.reduce(function (s, d) { return s + d.justified; }, 0);
  const expected = counted.reduce(function (s, d) { return s + d.target; }, 0);
  const balance = counted.reduce(function (s, d) { return s + d.balance; }, 0);
  lines.push([name, "TOTAL — " + counted.length + " dia(s)", "", "", "",
    formatDurationBE_(worked), formatDurationBE_(justified), formatDurationBE_(expected),
    formatSignedBE_(balance), ""].map(csvCellBE_).join(","));
  return { csv: "\uFEFF" + lines.join("\n"), rows: lines.slice(1), worked: worked, justified: justified,
    expected: expected, balance: balance, daysCounted: counted.length };
}

// Quem o e-mail indica para tirar d\u00FAvidas.
const CONTACT_NAME_BE = "Fabio";

const MONTH_NAMES_BE = ["", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
  "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];

// O mês a reportar é o que acabou de fechar.
function previousMonthBE_(now) {
  const last = new Date(now.getFullYear(), now.getMonth(), 1);
  last.setDate(0);   // último dia do mês anterior
  return { month: last.getMonth() + 1, year: last.getFullYear() };
}

// Chamada pelo gatilho mensal.
function monthlyReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const users = readUsers_(ss);
  const records = readRecords_(getRecordSheet_(ss));
  records.forEach(function (r) { r.date = brDateBE_(r.date); r.time = hmsBE_(r.time); });

  const target = previousMonthBE_(new Date());
  const mm = target.month < 10 ? "0" + target.month : String(target.month);
  const yy = String(target.year);
  const label = MONTH_NAMES_BE[target.month] + "/" + target.year;
  let sent = 0;
  const hasEmail = function (u) { return u.email && u.email.indexOf("@") > -1; };
  const team = [];   // resumo de todo mundo, para o e-mail dos admins

  users.forEach(function (u) {
    const mine = records.filter(function (r) {
      if (String(r.user) !== u.key) return false;
      const p = String(r.date).split("/");                         // DD/MM/YYYY
      return p.length === 3 && p[1] === mm && p[2] === yy;
    });
    if (!mine.length) {                                             // nada no mês, não manda
      if (!u.admin) team.push({ name: u.name, built: null });
      return;
    }

    const built = buildUserCsvBE_(u.name, summariseUserDaysBE_(mine, target));
    if (!u.admin) team.push({ name: u.name, built: built });
    if (!hasEmail(u)) return;                                       // sem endereço, pula
    const blob = Utilities.newBlob(built.csv, "text/csv", "ponto_" + u.key + "_" + mm + "-" + yy + ".csv");
    const body = "Oi " + u.name + ",\n\n"
      + "Segue em anexo o seu relatório de ponto de " + label + " (CSV).\n\n"
      + "Resumo do mês:\n"
      + "• Dias contados: " + built.daysCounted + "\n"
      + "• Horas trabalhadas: " + formatDurationBE_(built.worked) + "\n"
      + "• Saldo do mês: " + formatSignedBE_(built.balance) + "\n\n"
      + "Qualquer dúvida, fale com o " + CONTACT_NAME_BE + ".\n\n— Credix Time Tracking";
    MailApp.sendEmail({ to: u.email, subject: "Seu ponto — " + label, body: body,
      attachments: [blob], name: "Credix Time Tracking" });
    sent++;
    Logger.log("Relatório enviado para " + u.email + " (" + label + ")");
  });

  // Cada admin com e-mail recebe o resumo do time inteiro: uma linha por pessoa
  // no corpo e um CSV só com o detalhe dia a dia de todo mundo.
  const withData = team.filter(function (t) { return t.built; });
  if (withData.length) {
    team.sort(function (a, b) { return a.name.localeCompare(b.name); });
    const lines = team.map(function (t) {
      return t.built
        ? "• " + t.name + " — " + t.built.daysCounted + " dia(s), "
          + formatDurationBE_(t.built.worked) + " trabalhadas"
          + (t.built.justified ? " + " + formatDurationBE_(t.built.justified) + " justificadas" : "")
          + ", saldo " + formatSignedBE_(t.built.balance)
        : "• " + t.name + " — sem registros no mês";
    });
    const header = "Collaborator,Date,Clock In,Lunch,Clock Out,Worked,Justified,Target,Balance,Note";
    const rows = [];
    team.forEach(function (t) { if (t.built) Array.prototype.push.apply(rows, t.built.rows); });
    const teamBlob = Utilities.newBlob("﻿" + header + "\n" + rows.join("\n"), "text/csv",
      "ponto_time_" + mm + "-" + yy + ".csv");
    users.forEach(function (a) {
      if (!a.admin || !hasEmail(a)) return;
      const body = "Oi " + a.name + ",\n\n"
        + "Segue o resumo de ponto do time de " + label + ". O CSV em anexo traz o detalhe dia a dia de cada pessoa.\n\n"
        + lines.join("\n") + "\n\n— Credix Time Tracking";
      MailApp.sendEmail({ to: a.email, subject: "Ponto do time — " + label, body: body,
        attachments: [teamBlob], name: "Credix Time Tracking" });
      sent++;
      Logger.log("Resumo do time enviado para " + a.email + " (" + label + ")");
    });
  }
  Logger.log(sent + " e-mail(s) enviado(s) referente(s) a " + label + ".");
}

// Rode UMA vez no editor (▶ Run) para criar o gatilho mensal (dia 1, ~7h).
// Reexecutar não duplica — remove o gatilho anterior desta função antes.
function setupMonthlyEmails() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "monthlyReport") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("monthlyReport").timeBased().onMonthDay(1).atHour(7).create();
  Logger.log("Gatilho mensal criado: monthlyReport, todo dia 1 por volta das 7h.");
}
