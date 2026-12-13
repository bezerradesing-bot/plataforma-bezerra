/**
 * Bezerra Design — backend Google Apps Script
 *
 * Modelo de dados:
 * - Google Sheets guarda o estado operacional em uma única linha JSON por aba.
 * - Google Drive guarda arquivos enviados.
 * - Credenciais nunca são devolvidas ao site. Senhas ficam com hash SHA-256 + salt.
 *
 * Fluxo:
 * 1) Em Configurações do projeto > Propriedades do script, defina ADMIN_TOKEN.
 * 2) Opcional: defina SPREADSHEET_ID e DRIVE_FOLDER_ID.
 * 3) Execute setupPlatform() uma vez e autorize.
 * 4) Publique como Web App (executar como você; acesso: qualquer pessoa).
 *
 * Observação: qualquer pessoa pode chamar a URL pública, mas nenhuma ação útil
 * é executada sem ADMIN_LOGIN, CLIENT_LOGIN ou um token temporário válido.
 */

const CONFIG = {
  appName: 'Bezerra Design Platform',
  stateSheetName: 'PlatformState',
  usersSheetName: 'Users',
  filesSheetName: 'Files',
  auditSheetName: 'AuditLog',
  tokenMinutes: 12 * 60,
  maxUploadBase64Chars: 18 * 1024 * 1024,
  maxProjectJsonChars: 9 * 1024 * 1024
};

function getProps_() {
  return PropertiesService.getScriptProperties();
}

function getSpreadsheet_() {
  const props = getProps_();
  const id = String(props.getProperty('SPREADSHEET_ID') || '').trim();
  if (id) return SpreadsheetApp.openById(id);
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet_(name, headers) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (headers && sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function setupPlatform() {
  const props = getProps_();
  const adminToken = String(props.getProperty('ADMIN_TOKEN') || '').trim();
  if (!adminToken || adminToken.length < 24) {
    throw new Error('Defina ADMIN_TOKEN com pelo menos 24 caracteres em Propriedades do script antes de executar setupPlatform().');
  }

  const stateSheet = getOrCreateSheet_(CONFIG.stateSheetName, ['id', 'updated_at', 'state_json']);
  if (stateSheet.getLastRow() < 2) {
    stateSheet.appendRow(['platform_state', new Date().toISOString(), JSON.stringify(createEmptyState_())]);
  }

  getOrCreateSheet_(CONFIG.usersSheetName, [
    'username', 'role', 'password_hash', 'salt', 'enabled', 'project_id', 'track', 'created_at', 'updated_at'
  ]);
  getOrCreateSheet_(CONFIG.filesSheetName, [
    'id', 'project_id', 'track', 'stage_index', 'file_name', 'mime_type', 'drive_file_id', 'drive_url', 'uploaded_by', 'created_at'
  ]);
  getOrCreateSheet_(CONFIG.auditSheetName, ['timestamp', 'actor', 'action', 'target', 'details']);

  const adminUser = String(props.getProperty('ADMIN_USER') || 'admin').trim().toLowerCase();
  upsertUser_(adminUser, 'admin', adminToken, true, '', '');
  return { ok: true, message: 'Plataforma inicializada. Publique o Web App e copie a URL /exec.' };
}

function createEmptyState_() {
  return {
    siteSettings: {},
    portfolioItems: [],
    briefings: [],
    itOrders: [],
    cashLedger: [],
    comments: [],
    paymentSettings: {},
    itTipsCarousels: [],
    gamerPromoConfig: {},
    itServices: [],
    itPartsCatalog: [],
    itServicesPriceCatalog: [],
    itFormOptions: [],
    auditLog: []
  };
}

function sha256Hex_(value) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(value),
    Utilities.Charset.UTF_8
  );
  return digest.map(function (b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function randomToken_(bytes) {
  bytes = bytes || 32;
  const raw = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  return sha256Hex_(raw + ':' + Date.now() + ':' + bytes).slice(0, bytes * 2);
}

function hashPassword_(password, salt) {
  return sha256Hex_(salt + '::' + String(password || ''));
}

function upsertUser_(username, role, password, enabled, projectId, track) {
  const cleanUser = String(username || '').trim().toLowerCase();
  if (!cleanUser) throw new Error('Usuário inválido.');
  const sheet = getOrCreateSheet_(CONFIG.usersSheetName, [
    'username', 'role', 'password_hash', 'salt', 'enabled', 'project_id', 'track', 'created_at', 'updated_at'
  ]);
  const values = sheet.getDataRange().getValues();
  const now = new Date().toISOString();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).toLowerCase() === cleanUser) {
      const salt = password ? randomToken_(16) : String(values[i][3] || '');
      const hash = password ? hashPassword_(password, salt) : String(values[i][2] || '');
      sheet.getRange(i + 1, 1, 1, 9).setValues([[
        cleanUser, role, hash, salt, enabled ? 'TRUE' : 'FALSE', projectId || '', track || '', values[i][7] || now, now
      ]]);
      return;
    }
  }
  const salt = randomToken_(16);
  sheet.appendRow([
    cleanUser, role, hashPassword_(password || '', salt), salt,
    enabled ? 'TRUE' : 'FALSE', projectId || '', track || '', now, now
  ]);
}

function findUser_(username) {
  const cleanUser = String(username || '').trim().toLowerCase();
  if (!cleanUser) return null;
  const sheet = getOrCreateSheet_(CONFIG.usersSheetName, [
    'username', 'role', 'password_hash', 'salt', 'enabled', 'project_id', 'track', 'created_at', 'updated_at'
  ]);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim().toLowerCase() === cleanUser) {
      return {
        row: i + 1,
        username: String(values[i][0]),
        role: String(values[i][1] || ''),
        passwordHash: String(values[i][2] || ''),
        salt: String(values[i][3] || ''),
        enabled: parseBoolean_(values[i][4]),
        projectId: String(values[i][5] || ''),
        track: String(values[i][6] || '')
      };
    }
  }
  return null;
}

function parseBoolean_(value) {
  return value === true || String(value).toUpperCase() === 'TRUE' || String(value) === '1';
}

function verifyPassword_(user, password) {
  if (!user || !user.enabled) return false;
  return hashPassword_(password || '', user.salt) === user.passwordHash;
}

function getState_() {
  const sheet = getOrCreateSheet_(CONFIG.stateSheetName, ['id', 'updated_at', 'state_json']);
  const values = sheet.getDataRange().getValues();
  const chunks = [];
  for (let i = 1; i < values.length; i++) {
    const id = String(values[i][0] || '');
    if (id === 'platform_state') chunks[0] = String(values[i][2] || '');
    else {
      const match = id.match(/^platform_state_(\d+)$/);
      if (match) chunks[Number(match[1])] = String(values[i][2] || '');
    }
  }
  const json = chunks.filter(x => x !== undefined).join('');
  if (json) {
    try { return JSON.parse(json); } catch (err) { throw new Error('Estado salvo no Sheets está inválido.'); }
  }
  const initial = JSON.stringify(createEmptyState_());
  sheet.appendRow(['platform_state', new Date().toISOString(), initial]);
  return JSON.parse(initial);
}

function saveState_(state) {
  const json = JSON.stringify(state || createEmptyState_());
  if (json.length > CONFIG.maxProjectJsonChars) {
    throw new Error('O estado ultrapassou o limite interno. Remova imagens embutidas; arquivos devem ficar no Drive.');
  }
  const sheet = getOrCreateSheet_(CONFIG.stateSheetName, ['id', 'updated_at', 'state_json']);
  const values = sheet.getDataRange().getValues();
  const updatedAt = new Date().toISOString();
  const chunkSize = 40000; // margem abaixo do limite de 50.000 caracteres por célula do Sheets
  const chunks = [];
  for (let i = 0; i < json.length; i += chunkSize) chunks.push(json.slice(i, i + chunkSize));
  const existingRows = [];
  for (let i = 1; i < values.length; i++) {
    const id = String(values[i][0] || '');
    if (id === 'platform_state' || /^platform_state_\d+$/.test(id)) existingRows.push(i + 1);
  }
  const rows = chunks.map((chunk, index) => [index === 0 ? 'platform_state' : 'platform_state_' + index, updatedAt, chunk]);
  const startRow = existingRows.length ? Math.min.apply(null, existingRows) : sheet.getLastRow() + 1;
  if (existingRows.length) sheet.getRange(startRow, 1, existingRows.length, 3).clearContent();
  sheet.getRange(startRow, 1, rows.length, 3).setValues(rows);
}

function stripInlineFileData_(state) {
  const clone = JSON.parse(JSON.stringify(state || createEmptyState_()));
  ['briefings', 'itOrders'].forEach(function (key) {
    (clone[key] || []).forEach(function (project) {
      (project.stages || []).forEach(function (stage) {
        (stage.files || []).forEach(function (file) {
          delete file.dataUrl;
          delete file.base64;
        });
      });
      delete project.paymentProofUrl;
      delete project.paymentProofDataUrl;
      (project.installments || []).forEach(function (inst) {
        delete inst.proofUrl;
        delete inst.proofDataUrl;
      });
    });
  });
  return clone;
}

function audit_(actor, action, target, details) {
  try {
    const sheet = getOrCreateSheet_(CONFIG.auditSheetName, ['timestamp', 'actor', 'action', 'target', 'details']);
    sheet.appendRow([new Date().toISOString(), actor || '', action || '', target || '', String(details || '').slice(0, 2000)]);
  } catch (err) {}
}

function createSession_(user) {
  const cache = CacheService.getScriptCache();
  const token = randomToken_(32);
  const payload = {
    username: user.username,
    role: user.role,
    projectId: user.projectId || '',
    track: user.track || '',
    expiresAt: Date.now() + (CONFIG.tokenMinutes * 60 * 1000)
  };
  cache.put('session:' + token, JSON.stringify(payload), CONFIG.tokenMinutes * 60);
  return token;
}

function readSession_(token) {
  const clean = String(token || '').trim();
  if (!clean) return null;
  const raw = CacheService.getScriptCache().get('session:' + clean);
  if (!raw) return null;
  try {
    const session = JSON.parse(raw);
    if (!session.expiresAt || session.expiresAt < Date.now()) return null;
    return session;
  } catch (err) {
    return null;
  }
}

function requireAdmin_(body) {
  const session = readSession_(body && body.token);
  if (!session || session.role !== 'admin') throw unauthorized_();
  return session;
}

function requireClientProject_(body, requestedProjectId, requestedTrack) {
  const session = readSession_(body && body.token);
  if (!session || session.role !== 'client' || !session.projectId) throw unauthorized_();
  if (requestedProjectId && String(requestedProjectId) !== String(session.projectId)) throw forbidden_();
  if (requestedTrack && String(requestedTrack) !== String(session.track)) throw forbidden_();
  return session;
}

function unauthorized_() {
  const err = new Error('Sessão inválida ou expirada. Faça login novamente.');
  err.status = 401;
  return err;
}

function forbidden_() {
  const err = new Error('Você não tem permissão para acessar este projeto.');
  err.status = 403;
  return err;
}

function jsonResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function errorResponse_(err) {
  const status = err && err.status ? err.status : 400;
  return jsonResponse_({ ok: false, status: status, message: String(err && err.message ? err.message : err) });
}

function doGet() {
  return jsonResponse_({ ok: true, service: CONFIG.appName, message: 'Backend Bezerra Design ativo.' });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '').trim();

    if (action === 'ADMIN_LOGIN') return jsonResponse_(adminLogin_(body));
    if (action === 'CLIENT_LOGIN') return jsonResponse_(clientLogin_(body));

    if (action === 'ADMIN_SYNC_STATE') {
      const session = requireAdmin_(body);
      if (!body.state || typeof body.state !== 'object') throw new Error('Estado administrativo ausente.');
      saveState_(sanitizeStateForStorage_(body.state));
      audit_(session.username, action, 'platform_state', 'Estado sincronizado pelo Admin.');
      return jsonResponse_({ ok: true, updatedAt: new Date().toISOString() });
    }

    if (action === 'PROJECT_GET') {
      return jsonResponse_({ ok: true, project: getAuthorizedProject_(body) });
    }

    if (action === 'PROJECT_UPDATE_CLIENT') {
      return jsonResponse_({ ok: true, project: updateClientProject_(body) });
    }

    if (action === 'FILE_UPLOAD') {
      return jsonResponse_({ ok: true, file: uploadFile_(body) });
    }

    if (action === 'FILE_GET') {
      return jsonResponse_({ ok: true, file: getAuthorizedFile_(body) });
    }

    if (action === 'STAGE_FILES') {
      const session = requireAdmin_(body);
      const files = Array.isArray(body.files) ? body.files : [];
      const saved = files.map(function (file) {
        return uploadFile_({ ...body, file: file, session: session });
      });
      const found = getProjectFromState_(body.projectId, body.track);
      if (found.project && found.project.stages && found.project.stages[Number(body.stageIndex)]) {
        const stage = found.project.stages[Number(body.stageIndex)];
        if (!Array.isArray(stage.files)) stage.files = [];
        stage.files.push.apply(stage.files, saved);
        if (!Array.isArray(stage.history)) stage.history = [];
        stage.history.push({ action: saved.length + ' arquivo(s) enviado(s) pelo administrador', timestamp: new Date().toISOString() });
        saveState_(sanitizeStateForStorage_(found.state));
      }
      audit_(session.username, action, String(body.projectId || ''), saved.length + ' arquivo(s).');
      return jsonResponse_({ ok: true, files: saved });
    }

    if (action === 'ADMIN_MUTATION') {
      const session = requireAdmin_(body);
      const result = mutateAdminState_(body);
      audit_(session.username, action, String(body.payload && (body.payload.projectId || body.payload.projId || body.payload.refId) || ''), String(body.mutation || ''));
      return jsonResponse_({ ok: true, result: result });
    }

    const err = new Error('Ação não reconhecida.');
    err.status = 404;
    throw err;
  } catch (err) {
    return errorResponse_(err);
  }
}

function adminLogin_(body) {
  const user = findUser_(body.user);
  if (!user || user.role !== 'admin' || !verifyPassword_(user, body.pass)) {
    const err = new Error('Usuário ou senha inválidos.');
    err.status = 401;
    throw err;
  }
  const token = createSession_(user);
  audit_(user.username, 'ADMIN_LOGIN', '', 'Login administrativo.');
  return { ok: true, token: token, state: getState_() };
}

function clientLogin_(body) {
  const user = findUser_(body.user);
  if (!user || user.role !== 'client' || !verifyPassword_(user, body.pass)) {
    const err = new Error('Credenciais inválidas. Verifique o usuário e a senha enviados pelo estúdio.');
    err.status = 401;
    throw err;
  }
  const project = findProjectInState_(user.projectId, user.track);
  if (!project) {
    const err = new Error('Projeto do cliente não encontrado.');
    err.status = 404;
    throw err;
  }
  project.track = user.track;
  const token = createSession_(user);
  audit_(user.username, 'CLIENT_LOGIN', user.projectId, 'Login do cliente.');
  return { ok: true, token: token, project: sanitizeProjectForClient_(project) };
}

function findProjectInState_(projectId, track) {
  const state = getState_();
  const list = track === 'it' ? (state.itOrders || []) : (state.briefings || []);
  const project = list.find(function (item) { return String(item.id) === String(projectId); });
  return project || null;
}

function getProjectFromState_(projectId, track) {
  const state = getState_();
  const list = track === 'it' ? (state.itOrders || []) : (state.briefings || []);
  const index = list.findIndex(function (item) { return String(item.id) === String(projectId); });
  return { state: state, list: list, index: index, project: index >= 0 ? list[index] : null };
}

function getAuthorizedProject_(body) {
  const session = readSession_(body.token);
  const projectId = body.projectId || body.refId || (session && session.projectId);
  const track = body.track || body.kind || (session && session.track);
  if (session && session.role === 'admin') {
    const found = findProjectInState_(projectId, track);
    if (!found) throw new Error('Projeto não encontrado.');
    found.track = track;
    return sanitizeProjectForClient_(found);
  }
  const clientSession = requireClientProject_(body, projectId, track);
  const project = findProjectInState_(clientSession.projectId, clientSession.track);
  if (!project) throw new Error('Projeto não encontrado.');
  project.track = clientSession.track;
  return sanitizeProjectForClient_(project);
}

function sanitizeProjectForClient_(project) {
  const clone = JSON.parse(JSON.stringify(project || {}));
  if (clone.clientCredentials) {
    clone.clientCredentials = {
      user: clone.clientCredentials.user || '',
      enabled: clone.clientCredentials.enabled === true
    };
  }
  if (Array.isArray(clone.stages)) {
    clone.stages = clone.stages.map(function (stage) {
      const copy = { ...stage };
      if (Array.isArray(copy.files)) {
        copy.files = copy.files.map(function (file) {
          return {
            name: file.name || '',
            type: file.type || '',
            driveUrl: file.driveUrl || file.url || '',
            driveFileId: file.driveFileId || file.id || ''
          };
        });
      }
      return copy;
    });
  }
  return clone;
}

function sanitizeStateForStorage_(state) {
  const clone = stripInlineFileData_(state || createEmptyState_());
  ['briefings', 'itOrders'].forEach(function (key) {
    (clone[key] || []).forEach(function (project) {
      const cred = project.clientCredentials || {};
      project.clientCredentials = {
        user: cred.user || '',
        enabled: cred.enabled === true,
        createdAt: cred.createdAt || '',
        updatedAt: cred.updatedAt || ''
      };
      if (Array.isArray(project.stages)) {
        project.stages.forEach(function (stage) {
          if (Array.isArray(stage.files)) {
            stage.files = stage.files.map(function (file) {
              return {
                name: file.name || '',
                type: file.type || '',
                driveFileId: file.driveFileId || file.id || '',
                driveUrl: file.driveUrl || file.url || ''
              };
            });
          }
        });
      }
    });
  });
  delete clone.adminCredentials;
  if (clone.siteSettings) delete clone.siteSettings.customLogoDataUrl;
  return clone;
}

function updateClientProject_(body) {
  const projectId = body.projectId || body.refId;
  const track = body.track || body.kind;
  const session = requireClientProject_(body, projectId, track);
  const found = getProjectFromState_(session.projectId, session.track);
  if (!found.project) throw new Error('Projeto não encontrado.');

  const update = body.project && typeof body.project === 'object' ? body.project : {};
  if (update.receiptData && typeof update.receiptData === 'object') {
    found.project.receiptData = { ...(found.project.receiptData || {}), ...update.receiptData };
  }
  if (Array.isArray(update.installmentProofs)) {
    found.project.installmentProofs = update.installmentProofs;
  }
  if (String(body.actionType || '') === 'CLIENT_COMMENT' && body.text) {
    appendClientComment_(found.project, body);
  }
  if (String(body.actionType || '') === 'CLIENT_APPROVE_STAGE') {
    approveClientStage_(found.project, body);
  }
  if (String(body.actionType || '') === 'CLIENT_UPLOAD_PROOF' && body.file) {
    const uploaded = uploadFile_({
      ...body,
      projectId: session.projectId,
      track: session.track,
      uploadedBy: session.username
    });
    found.project.paymentProofName = uploaded.name;
    found.project.paymentProofUrl = uploaded.driveUrl;
    found.project.paymentProofDriveFileId = uploaded.driveFileId;
  }
  if (String(body.actionType || '') === 'CLIENT_UPLOAD_INSTALLMENT_PROOF' && body.file) {
    const uploaded = uploadFile_({
      ...body,
      projectId: session.projectId,
      track: session.track,
      uploadedBy: session.username
    });
    if (!Array.isArray(found.project.installmentProofs)) found.project.installmentProofs = [];
    found.project.installmentProofs.push({
      installmentIndex: Number(body.instIdx || 0),
      name: uploaded.name,
      driveFileId: uploaded.driveFileId,
      driveUrl: uploaded.driveUrl,
      createdAt: new Date().toISOString()
    });
  }

  found.state[session.track === 'it' ? 'itOrders' : 'briefings'][found.index] = found.project;
  saveState_(sanitizeStateForStorage_(found.state));
  audit_(session.username, 'PROJECT_UPDATE_CLIENT', session.projectId, String(body.actionType || 'update'));
  const result = sanitizeProjectForClient_(found.project);
  result.track = session.track;
  return result;
}

function appendClientComment_(project, body) {
  const stageIndex = Number(body.stageIndex || 0);
  if (!Array.isArray(project.stages) || !project.stages[stageIndex]) return;
  const stage = project.stages[stageIndex];
  if (!Array.isArray(stage.comments)) stage.comments = [];
  if (!Array.isArray(stage.history)) stage.history = [];
  const timestamp = new Date().toISOString();
  const text = String(body.text || '').trim();
  const author = String(project.nome || project.empresa || 'Cliente');
  stage.comments.push({ author: author, role: 'client', text: text, timestamp: timestamp });
  stage.history.push({ action: 'Alteração solicitada pelo cliente', timestamp: timestamp });
  stage.status = 'revision_requested';
}

function approveClientStage_(project, body) {
  const stageIndex = Number(body.stageIdx != null ? body.stageIdx : body.stageIndex || 0);
  if (!Array.isArray(project.stages) || !project.stages[stageIndex]) return;
  const stage = project.stages[stageIndex];
  stage.status = 'completed';
  stage.completedAt = String(body.acceptedAt || new Date().toISOString());
  if (!Array.isArray(stage.history)) stage.history = [];
  stage.history.push({ action: 'Etapa aprovada pelo cliente', timestamp: stage.completedAt });
  const next = project.stages[stageIndex + 1];
  if (next && next.status === 'pending') next.status = 'in_progress';
}


function mutateAdminState_(body) {
  const mutation = String(body.mutation || '');
  const payload = body.payload && typeof body.payload === 'object' ? body.payload : {};
  const state = getState_();
  const projectId = payload.projectId || payload.projId || payload.refId || '';
  const track = payload.track || payload.kind || '';
  const found = projectId ? getProjectFromState_(projectId, track) : { state: state, project: null };

  function ensureProject() {
    if (!found.project) throw new Error('Projeto não encontrado.');
    return found.project;
  }

  if (mutation === 'SAVE_PAYMENT_SETTINGS') {
    if (payload.paymentSettings && typeof payload.paymentSettings === 'object') {
      state.paymentSettings = { ...(state.paymentSettings || {}), ...payload.paymentSettings };
    }
    if (!state.siteSettings) state.siteSettings = {};
    if (payload.paymentSettings && payload.paymentSettings.defaultPixKey) state.siteSettings.pixKey = payload.paymentSettings.defaultPixKey;
    if (payload.paymentSettings && Array.isArray(payload.paymentSettings.availableMethods)) state.siteSettings.availableMethods = payload.paymentSettings.availableMethods;
  } else if (mutation === 'APPLY_GLOBAL_PIX') {
    const pix = String(payload.defaultPixKey || '');
    if (!state.siteSettings) state.siteSettings = {};
    state.siteSettings.pixKey = pix;
    ['briefings', 'itOrders'].forEach(function (key) {
      (state[key] || []).forEach(function (project) {
        if (project.paymentStatus !== 'paid') project.pixKey = pix;
      });
    });
  } else if (mutation === 'CONFIG_PAYMENT') {
    const project = ensureProject();
    project.paymentMethod = payload.method || project.paymentMethod;
    project.pixKey = payload.pixKey || project.pixKey;
    project.paymentAmount = payload.amount || project.paymentAmount;
    if (project.paymentStatus !== 'paid') {
      project.paymentStatus = String(payload.method || '').toLowerCase().includes('dinheiro') && !String(payload.method || '').toLowerCase().includes('pix') ? 'awaiting_cash' : 'pending_proof';
    }
  } else if (mutation === 'SAVE_INSTALLMENTS') {
    const project = ensureProject();
    project.installments = Array.isArray(payload.installments) ? payload.installments : [];
    project.paymentStatus = project.installments.every(function (i) { return i.status === 'paid'; }) && project.installments.length ? 'paid' : 'pending_proof';
  } else if (mutation === 'TOGGLE_INSTALLMENT') {
    const project = ensureProject();
    const inst = project.installments && project.installments[Number(payload.instIdx)];
    if (!inst) throw new Error('Parcela não encontrada.');
    const now = new Date().toISOString();
    inst.status = inst.status === 'paid' ? 'pending' : 'paid';
    inst.paidAt = inst.status === 'paid' ? now : '';
    if (project.installments.every(function (i) { return i.status === 'paid'; })) {
      project.paymentStatus = 'paid';
      project.paymentDate = now;
    } else {
      project.paymentStatus = 'pending_proof';
    }
  } else if (mutation === 'FINISH_SERVICE') {
    const project = ensureProject();
    project.projectClosed = true;
    project.closedAt = payload.closedAt || new Date().toISOString();
    project.status = 'Concluído';
    (project.stages || []).forEach(function (stage) {
      if (stage.status !== 'completed') {
        stage.status = 'completed';
        stage.completedAt = stage.completedAt || project.closedAt;
        if (!Array.isArray(stage.history)) stage.history = [];
        stage.history.push({ action: 'Etapa concluída ao finalizar o serviço', timestamp: project.closedAt });
      }
    });
  } else if (mutation === 'REOPEN_SERVICE') {
    const project = ensureProject();
    project.projectClosed = false;
    project.closedAt = '';
    project.status = 'Em Produção';
  } else if (mutation === 'CLIENT_CREDENTIALS_SAVE' || mutation === 'CLIENT_CREDENTIALS_TOGGLE') {
    const project = ensureProject();
    const username = String(payload.user || '').trim().toLowerCase();
    const enabled = mutation === 'CLIENT_CREDENTIALS_TOGGLE' ? payload.enabled === true : (project.clientCredentials && project.clientCredentials.enabled === true);
    if (!username && mutation === 'CLIENT_CREDENTIALS_SAVE') throw new Error('Informe usuário e senha para salvar.');
    if (payload.pass) upsertUser_(username, 'client', String(payload.pass), enabled, String(project.id), track);
    else if (username) {
      const existing = findUser_(username);
      if (existing) upsertUser_(username, 'client', '', enabled, String(project.id), track);
    }
    project.clientCredentials = {
      user: username || (project.clientCredentials && project.clientCredentials.user) || '',
      enabled: enabled,
      createdAt: (project.clientCredentials && project.clientCredentials.createdAt) || new Date().toISOString(),
      updatedAt: new Date().toISOString()
    };
  } else if (mutation === 'ADMIN_CREDENTIALS_SAVE') {
    const username = String(payload.user || '').trim().toLowerCase();
    if (!username) throw new Error('Informe um usuário para o administrador.');
    if (payload.pass) upsertUser_(username, 'admin', String(payload.pass), true, '', '');
  } else {
    throw new Error('Mutação administrativa não reconhecida: ' + mutation);
  }

  saveState_(sanitizeStateForStorage_(state));
  return { ok: true, updatedAt: new Date().toISOString() };
}

function getDriveFolder_() {
  const props = getProps_();
  const folderId = String(props.getProperty('DRIVE_FOLDER_ID') || '').trim();
  if (folderId) return DriveApp.getFolderById(folderId);
  const folder = DriveApp.getFolderById('171SQ4EgNkNaSXjnqB9jItUaniWK4zW7f');
  return folder;
}

function decodeBase64File_(file) {
  const dataUrl = String((file && (file.dataUrl || file.base64)) || '');
  const match = dataUrl.match(/^data:([^;,]+)?(;base64)?,(.*)$/s);
  if (!match) throw new Error('Arquivo inválido.');
  const mimeType = String(file.type || match[1] || 'application/octet-stream');
  const isBase64 = match[2] != null || !dataUrl.includes(',');
  const payload = match[3] || '';
  if (payload.length > CONFIG.maxUploadBase64Chars) throw new Error('Arquivo grande demais para upload pela API.');
  const bytes = isBase64 ? Utilities.base64Decode(payload) : Utilities.newBlob(unescape(encodeURIComponent(payload))).getBytes();
  return { bytes: bytes, mimeType: mimeType };
}

function uploadFile_(body) {
  const session = body.session || readSession_(body.token);
  const isAdmin = session && session.role === 'admin';
  const projectId = body.projectId || body.refId || (session && session.projectId);
  const track = body.track || body.kind || (session && session.track);
  if (!isAdmin) requireClientProject_(body, projectId, track);

  const fileInput = body.file || body;
  const decoded = decodeBase64File_(fileInput);
  const rawName = String(fileInput.name || 'arquivo').replace(/[\\/:*?"<>|]/g, '-').slice(0, 160);
  const folder = getDriveFolder_();
  const blob = Utilities.newBlob(decoded.bytes, decoded.mimeType, rawName);
  const driveFile = folder.createFile(blob);
  // Arquivo fica privado; a URL de compartilhamento não é pública. O endpoint
  // autenticado FILE_GET serve o arquivo apenas ao Admin ou cliente do projeto.

  const record = {
    id: driveFile.getId(),
    name: driveFile.getName(),
    type: decoded.mimeType,
    driveFileId: driveFile.getId(),
    driveUrl: driveFile.getUrl(),
    url: driveFile.getUrl(),
    projectId: String(projectId || ''),
    track: String(track || ''),
    stageIndex: body.stageIndex != null ? Number(body.stageIndex) : null,
    uploadedBy: session ? session.username : '',
    createdAt: new Date().toISOString()
  };

  const sheet = getOrCreateSheet_(CONFIG.filesSheetName, [
    'id', 'project_id', 'track', 'stage_index', 'file_name', 'mime_type', 'drive_file_id', 'drive_url', 'uploaded_by', 'created_at'
  ]);
  sheet.appendRow([
    record.id, record.projectId, record.track, record.stageIndex, record.name, record.type,
    record.driveFileId, record.driveUrl, record.uploadedBy, record.createdAt
  ]);
  audit_(record.uploadedBy, 'FILE_UPLOAD', record.projectId, record.name);
  return record;
}

function findFileRecord_(driveFileId) {
  if (!driveFileId) return null;
  const sheet = getOrCreateSheet_(CONFIG.filesSheetName, [
    'id', 'project_id', 'track', 'stage_index', 'file_name', 'mime_type', 'drive_file_id', 'drive_url', 'uploaded_by', 'created_at'
  ]);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][6]) === String(driveFileId)) {
      return {
        projectId: String(values[i][1] || ''),
        track: String(values[i][2] || ''),
        name: String(values[i][4] || ''),
        mimeType: String(values[i][5] || ''),
        driveFileId: String(values[i][6] || '')
      };
    }
  }
  return null;
}

function getAuthorizedFile_(body) {
  const session = readSession_(body.token);
  if (!session) throw unauthorized_();
  const record = findFileRecord_(body.driveFileId || body.fileId || body.id);
  if (!record) throw new Error('Arquivo não encontrado.');
  if (session.role !== 'admin') requireClientProject_(body, record.projectId, record.track);
  const file = DriveApp.getFileById(record.driveFileId);
  const blob = file.getBlob();
  const mimeType = record.mimeType || blob.getContentType();
  return {
    name: record.name || file.getName(),
    mimeType: mimeType,
    dataUrl: 'data:' + mimeType + ';base64,' + Utilities.base64Encode(blob.getBytes())
  };
}

